using System.Collections.Concurrent;
using Android.App;
using Android.Content;
using Android.Hardware.Usb;

namespace StfUsbAudioProbe.Platforms.Android;

// Explicit component + Exported=false: only this app and Android's delegated
// PendingIntent can deliver permission results. Mutable is needed for the USB
// service's result extras; Android 14+ requires an explicit mutable intent.
[BroadcastReceiver(Enabled = true, Exported = false)]
public sealed class UsbPermissionReceiver : BroadcastReceiver
{
    private const string Action = "com.resonic.stf.usbaudioprobe.USB_PERMISSION";
    private const string NonceExtra = "probe_request_nonce";
    private static readonly ConcurrentDictionary<string, TaskCompletionSource<bool>> Pending = new();
    private static int _requestCode;

    public override void OnReceive(Context? context, Intent? intent)
    {
        if (intent?.Action != Action)
            return;
        string? nonce = intent.GetStringExtra(NonceExtra);
        if (nonce != null && Pending.TryRemove(nonce, out var completion))
            completion.TrySetResult(intent.GetBooleanExtra(UsbManager.ExtraPermissionGranted, false));
    }

    internal static async Task RequestAsync(Context context, UsbManager manager,
        UsbDevice device, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (manager.HasPermission(device))
            return;
        string nonce = Guid.NewGuid().ToString("N");
        var completion = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        if (!Pending.TryAdd(nonce, completion))
            throw new InvalidOperationException("Unable to create the USB permission request.");
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeout.CancelAfter(TimeSpan.FromSeconds(60));
        using var intent = new Intent(context, typeof(UsbPermissionReceiver));
        intent.SetAction(Action);
        intent.PutExtra(NonceExtra, nonce);
        PendingIntent? pendingIntent = null;
        try
        {
            pendingIntent = PendingIntent.GetBroadcast(context,
                Interlocked.Increment(ref _requestCode), intent,
                PendingIntentFlags.Mutable | PendingIntentFlags.UpdateCurrent)
                ?? throw new InvalidOperationException("Unable to create the USB permission PendingIntent.");
            manager.RequestPermission(device, pendingIntent);
            bool granted = await completion.Task.WaitAsync(timeout.Token).ConfigureAwait(false);
            if (!granted || !manager.HasPermission(device))
                throw new UnauthorizedAccessException($"USB access was not granted for {device.DeviceName}.");
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            throw new TimeoutException($"No USB permission response arrived within 60 seconds for {device.DeviceName}.");
        }
        finally
        {
            Pending.TryRemove(nonce, out _);
            pendingIntent?.Cancel();
            pendingIntent?.Dispose();
        }
    }
}
