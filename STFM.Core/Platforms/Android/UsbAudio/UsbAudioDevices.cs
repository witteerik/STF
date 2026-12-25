// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using Android.Content;
using Android.Hardware.Usb;
using STFN.Core.Audio;
using System.Runtime.InteropServices;
using System.Text.Json;

namespace STFM;

internal static class UsbAudioDevices
{
    internal sealed record AuthorizedDevice(AndroidUsbDeviceIdentity Identity, int DeviceId,
        string Product, string Firmware, string ProbeJson);
    private static readonly object CacheGate = new();
    private static AuthorizedDevice[] cached = [];
    internal static Context Context => Android.App.Application.Context;
    internal static UsbManager Manager => Context.GetSystemService(Context.UsbService) as UsbManager
        ?? throw new InvalidOperationException("Android's USB host service is unavailable.");

    internal static void RequirePlatform()
    {
        if (!System.OperatingSystem.IsAndroidVersionAtLeast(36) || RuntimeInformation.ProcessArchitecture != Architecture.Arm64)
            throw new PlatformNotSupportedException("The direct USB player requires Android 16 or newer on ARM64. Select AudioTrackBased for other devices.");
    }

    internal static string AutomaticRoutingSetting()
    {
        // Android's Developer options controller stores this per-user setting
        // in Secure. A Global lookup returns unset even when the switch is on.
        try { return Android.Provider.Settings.Secure.GetString(Context.ContentResolver,
            "usb_audio_automatic_routing_disabled") ?? "unset"; }
        catch (Exception ex) { return "unreadable: " + ex.Message; }
    }

    internal static void RequireAutomaticRoutingDisabled()
    {
        string value = AutomaticRoutingSetting();
        if (value == "1") return;

        string observed = "Settings.Secure[usb_audio_automatic_routing_disabled] = " + value;
        // AOSP treats an absent value as 0. A failed/malformed read is different
        // from an off switch and must not be reported as a user setting error.
        string message = value is "0" or "unset"
            ? "Turn ON Developer options > Disable USB audio routing (Swedish: Inaktivera ljud via USB), " +
              "then reconnect the DACs and try again. The switch must be ON to disable automatic routing."
            : "STF could not verify the USB audio-routing option. Check that Developer options > " +
              "Disable USB audio routing (Inaktivera ljud via USB) is ON, then try again. " +
              "If it is already on, include the setting-read details below when reporting the problem.";
        throw new InvalidOperationException(message + "\n\n" + observed);
    }

    internal static async Task PrepareAsync(IEnumerable<AndroidUsbAudioPlayerSettings> configurations,
        CancellationToken cancellationToken = default)
    {
        RequirePlatform();
        var settings = configurations.ToArray();
        foreach (var item in settings) item.Validate();
        var ids = settings.SelectMany(s => s.OrderedOutputDevices).Select(s => (s.VendorId, s.ProductId)).ToHashSet();
        var manager = Manager;
        var candidates = manager.DeviceList?.Values.Where(d => ids.Contains((d.VendorId, d.ProductId)))
            .OrderBy(d => d.DeviceName, StringComparer.Ordinal).ToArray() ?? [];
        if (candidates.Length == 0) throw new IOException("No configured DragonFly USB DAC is connected.");
        // Sequential permission dialogs. No stream or hardware gain is changed
        // until every selected physical card has been identified and authorized.
        foreach (var device in candidates)
            await UsbAudioPermissionReceiver.RequestAsync(Context, manager, device, cancellationToken).ConfigureAwait(false);
        var found = new List<AuthorizedDevice>();
        foreach (var device in candidates)
        {
            cancellationToken.ThrowIfCancellationRequested();
            found.Add(Probe(manager, device, 48000));
        }
        lock (CacheGate) cached = found.ToArray();
        foreach (var item in settings) _ = item.ResolveDevices(found.Select(d => d.Identity));
    }

    internal static async Task<string> InspectAvailableAsync()
    {
        RequirePlatform();
        var manager = Manager;
        var candidates = manager.DeviceList?.Values.Where(d => d.VendorId == 0x21b4 && d.ProductId is 0x0083 or 0x0085)
            .OrderBy(d => d.DeviceName, StringComparer.Ordinal).ToArray() ?? [];
        if (candidates.Length == 0) return "No DragonFly Black or Cobalt is currently connected.";
        var found = new List<AuthorizedDevice>();
        var report = new System.Text.StringBuilder("Direct USB descriptor inspection (no streaming or hardware gain changes).\n");
        foreach (var device in candidates)
        {
            try
            {
                await UsbAudioPermissionReceiver.RequestAsync(Context, manager, device, CancellationToken.None).ConfigureAwait(false);
                var inspected = Probe(manager, device, 48000);
                found.Add(inspected);
                var identity = inspected.Identity;
                string prefix = $"{identity.VendorId:x4}:{identity.ProductId:x4}";
                report.AppendLine($"\n{inspected.Product}; firmware={inspected.Firmware}; current path={identity.DeviceKey}");
                if (!string.IsNullOrEmpty(identity.SerialNumber))
                    report.AppendLine("Serial selector: " + prefix + "@serial:" + Uri.EscapeDataString(identity.SerialNumber));
                if (!string.IsNullOrEmpty(identity.PhysicalPort))
                    report.AppendLine("Hub-port selector: " + prefix + "@port:" + identity.PhysicalPort);
                report.AppendLine("Unique-model selector: " + prefix + " (valid only while exactly one matching device is connected)");
                report.AppendLine(inspected.ProbeJson);
            }
            catch (Exception ex) { report.AppendLine($"\n{device.DeviceName}: inspection failed: {ex.GetBaseException().Message}"); }
        }
        lock (CacheGate) cached = found.ToArray();
        return report.ToString();
    }

    internal static bool ArePresent(AndroidUsbAudioPlayerSettings settings)
    {
        try
        {
            RequirePlatform();
            settings.Validate();
            var manager = Manager;
            var current = manager.DeviceList;
            if (current == null) return false;
            AuthorizedDevice[] known;
            lock (CacheGate) known = cached.ToArray();
            var live = known.Where(item => current.TryGetValue(item.Identity.DeviceKey, out var device) &&
                device.DeviceId == item.DeviceId && device.VendorId == item.Identity.VendorId &&
                device.ProductId == item.Identity.ProductId && manager.HasPermission(device)).ToArray();
            _ = settings.ResolveDevices(live.Select(d => d.Identity));
            return true;
        }
        catch { return false; }
    }

    internal static AuthorizedDevice[] Resolve(AndroidUsbAudioPlayerSettings settings, int rate)
    {
        RequirePlatform();
        settings.Validate();
        var manager = Manager;
        var ids = settings.OrderedOutputDevices.Select(s => (s.VendorId, s.ProductId)).ToHashSet();
        var devices = manager.DeviceList?.Values.Where(d => ids.Contains((d.VendorId, d.ProductId))).ToArray() ?? [];
        var found = new List<AuthorizedDevice>();
        foreach (var device in devices)
        {
            if (!manager.HasPermission(device))
                throw new UnauthorizedAccessException($"USB access for {device.DeviceName} has expired. Reinitialize the sound player to grant access again.");
            found.Add(Probe(manager, device, rate));
        }
        var ordered = settings.ResolveDevices(found.Select(d => d.Identity));
        lock (CacheGate) cached = found.ToArray();
        return ordered.Select(identity => found.Single(d => d.Identity.DeviceKey == identity.DeviceKey)).ToArray();
    }

    internal static UsbAudioNative.Session Open(AuthorizedDevice selected, int rate, int capacityFrames, double volumeDb)
    {
        var manager = Manager;
        if (manager.DeviceList == null || !manager.DeviceList.TryGetValue(selected.Identity.DeviceKey, out var device) ||
            device.DeviceId != selected.DeviceId || !manager.HasPermission(device))
            throw new IOException($"The selected USB device disappeared: {selected.Identity.DeviceKey}.");
        UsbAudioNative.Session? session = null;
        try
        {
            using (var connection = manager.OpenDevice(device)
                ?? throw new IOException($"Android could not open {device.DeviceName}."))
            {
                try
                {
                    IntPtr handle = UsbAudioNative.Open(connection.FileDescriptor, rate, capacityFrames, volumeDb);
                    session = new UsbAudioNative.Session($"{selected.Product} ({device.DeviceName})", handle);
                }
                finally
                {
                    // Native dup(fd) must become the final file-context owner.
                    // A retained Java connection prevents USBFS last-close from
                    // cancelling kernel requests during emergency teardown.
                    connection.Close();
                }
            }
            return session;
        }
        catch
        {
            if (session != null) session.Close();
            throw;
        }
    }

    private static AuthorizedDevice Probe(UsbManager manager, UsbDevice device, int rate)
    {
        using var connection = manager.OpenDevice(device)
            ?? throw new IOException($"Android could not inspect {device.DeviceName}.");
        try
        {
            string json = UsbAudioNative.Probe(connection.FileDescriptor, rate);
            using var parsed = JsonDocument.Parse(json);
            var root = parsed.RootElement;
            if (root.TryGetProperty("ok", out var ok) && !ok.GetBoolean())
                throw new IOException($"Unsupported USB format on {device.DeviceName}: {json}");
            string port = root.TryGetProperty("physical_port", out var value) && value.ValueKind == JsonValueKind.String
                ? value.GetString() ?? "" : "";
            string serial;
            try { serial = device.SerialNumber ?? ""; }
            catch (Java.Lang.SecurityException) { serial = ""; }
            var identity = new AndroidUsbDeviceIdentity(device.DeviceName, device.VendorId, device.ProductId, serial, port);
            return new AuthorizedDevice(identity, device.DeviceId, device.ProductName ?? "USB DAC", device.Version ?? "", json);
        }
        finally { connection.Close(); }
    }

    internal static string DescribeKnown()
    {
        lock (CacheGate)
            return string.Join(Environment.NewLine, cached.Select(d =>
                $"{d.Product}; VID:PID={d.Identity.VendorId:X4}:{d.Identity.ProductId:X4}; " +
                $"serial={d.Identity.SerialNumber}; port={d.Identity.PhysicalPort}; path={d.Identity.DeviceKey}; " +
                $"AndroidId={d.DeviceId}; firmware={d.Firmware}{Environment.NewLine}{d.ProbeJson}"));
    }
}
