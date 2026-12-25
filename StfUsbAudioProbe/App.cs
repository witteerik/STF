using StfUsbAudioProbe.Services;

namespace StfUsbAudioProbe;

public sealed class App(MainPage page, UsbProbeService service) : Application
{
    protected override Window CreateWindow(IActivationState? activationState)
    {
        var window = new Window(new NavigationPage(page)) { Title = "STF Dual USB Probe" };
        window.Stopped += async (_, _) => await StopForLifecycleAsync("App moved to background");
        window.Destroying += async (_, _) => await StopForLifecycleAsync("App window closed");
        return window;
    }

    private async Task StopForLifecycleAsync(string reason)
    {
        try
        {
            await service.StopAsync(reason);
        }
        catch (Exception ex)
        {
            // Lifecycle event handlers must not tear down the process during USB cleanup.
            System.Diagnostics.Debug.WriteLine($"USB probe lifecycle stop: {ex}");
            Android.Util.Log.Error("STF.UsbProbe", $"Lifecycle stop failed: {ex}");
        }
    }
}
