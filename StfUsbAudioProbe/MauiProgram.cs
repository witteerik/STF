using Microsoft.Extensions.DependencyInjection;
using StfUsbAudioProbe.Services;

namespace StfUsbAudioProbe;

public static class MauiProgram
{
    public static MauiApp CreateMauiApp()
    {
        var builder = MauiApp.CreateBuilder();
        builder.UseMauiApp<App>();
        builder.Services.AddSingleton<UsbProbeService>();
        builder.Services.AddSingleton<MainPage>();
        return builder.Build();
    }
}
