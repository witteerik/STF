// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using System.Collections.Concurrent;
using Android.App;
using Android.Content;
using Android.Hardware.Usb;

namespace STFM;

[BroadcastReceiver(Enabled = true, Exported = false)]
public sealed class UsbAudioPermissionReceiver : BroadcastReceiver
{
    private const string Action = "STFM.USB_AUDIO_PERMISSION";
    private const string NonceExtra = "stf_usb_request_nonce";
    private static readonly ConcurrentDictionary<string, TaskCompletionSource<bool>> Pending = new();
    private static int requestCode;

    public override void OnReceive(Context? context, Intent? intent)
    {
        if (intent?.Action != Action) return;
        string? nonce = intent.GetStringExtra(NonceExtra);
        if (nonce != null && Pending.TryRemove(nonce, out var completion))
            completion.TrySetResult(intent.GetBooleanExtra(UsbManager.ExtraPermissionGranted, false));
    }

    internal static async Task RequestAsync(Context context, UsbManager manager, UsbDevice device,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (manager.HasPermission(device)) return;
        string nonce = Guid.NewGuid().ToString("N");
        var completion = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        if (!Pending.TryAdd(nonce, completion)) throw new InvalidOperationException("Unable to create the USB permission request.");
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeout.CancelAfter(TimeSpan.FromSeconds(60));
        using var intent = new Intent(context, typeof(UsbAudioPermissionReceiver));
        intent.SetAction(Action);
        intent.PutExtra(NonceExtra, nonce);
        PendingIntent? permission = null;
        try
        {
            // USB service supplies result extras; Android 14+ requires an
            // explicit component when creating a mutable PendingIntent.
            permission = PendingIntent.GetBroadcast(context, Interlocked.Increment(ref requestCode), intent,
                PendingIntentFlags.Mutable | PendingIntentFlags.UpdateCurrent)
                ?? throw new InvalidOperationException("Unable to create Android's USB permission intent.");
            manager.RequestPermission(device, permission);
            bool granted = await completion.Task.WaitAsync(timeout.Token).ConfigureAwait(false);
            if (!granted || !manager.HasPermission(device))
                throw new UnauthorizedAccessException($"USB permission was not granted for {device.DeviceName}.");
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            throw new TimeoutException($"No USB permission response arrived within 60 seconds for {device.DeviceName}.");
        }
        finally
        {
            Pending.TryRemove(nonce, out _);
            permission?.Cancel();
            permission?.Dispose();
        }
    }
}
