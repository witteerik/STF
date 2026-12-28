using Microsoft.Maui.ApplicationModel;
using Microsoft.Maui.Controls;
using Microsoft.Maui.Controls.Shapes;
using Microsoft.Maui.Graphics;
using StfUsbAudioProbe.Models;
using StfUsbAudioProbe.Services;

namespace StfUsbAudioProbe;

public sealed class MainPage : ContentPage
{
    private readonly UsbProbeService _service;
    private readonly Picker _deviceA = DevicePicker("Select USB output A");
    private readonly Picker _deviceB = DevicePicker("Select USB output B");
    private readonly Picker _channelsA = ChannelPicker();
    private readonly Picker _channelsB = ChannelPicker();
    private readonly Picker _mode = new() { Title = "Test outputs", ItemsSource = new[] { "Both A and B", "A only", "B only" }, SelectedIndex = 0 };
    private readonly Picker _duration = new() { Title = "Duration", ItemsSource = new[] { "5 seconds", "10 seconds", "20 seconds", "30 seconds" }, SelectedIndex = 1 };
    private readonly Slider _level = new() { Minimum = -90, Maximum = -30, Value = -60 };
    private readonly Label _levelText = Text("−60 dBFS", 20, true);
    private readonly CheckBox _bench = new();
    private readonly CheckBox _controlHardwareGain = new() { IsChecked = false };
    private readonly Label _hardwareModeText = Text("Hardware gain and mute are inherited.", 13);
    private readonly Label _status = Text("Connect the DACs and refresh devices.", 14);
    private readonly Label _statusA = Text("A: idle", 13);
    private readonly Label _statusB = Text("B: idle", 13);
    private readonly Label _hardwareStatusA = Text("A: not read yet", 13);
    private readonly Label _hardwareStatusB = Text("B: not read yet", 13);
    private readonly ActivityIndicator _activity = new() { Color = Color.FromArgb("#176B8A"), WidthRequest = 24, HeightRequest = 24 };
    private readonly Editor _log = new() { IsReadOnly = true, HeightRequest = 230, FontSize = 11, TextColor = Color.FromArgb("#263445"), BackgroundColor = Color.FromArgb("#F3F6F9") };
    private readonly Button _refresh = Button("Refresh devices");
    private readonly Button _inspect = Button("Inspect descriptors");
    private readonly Button _start = Button("Start test", true);
    private readonly Button _stop = Button("Stop");
    private readonly Button _share = Button("Share diagnostic report");
    private IReadOnlyList<UsbCandidate>? _shownDevices;
    private bool _pageBusy;
    private bool _appeared;

    public MainPage(UsbProbeService service)
    {
        _service = service;
        Title = "STF USB audio probe";
        BackgroundColor = Colors.White;
        SafeAreaEdges = new Microsoft.Maui.SafeAreaEdges(Microsoft.Maui.SafeAreaRegions.Container);

        _stop.BackgroundColor = Color.FromArgb("#9A2934");
        _stop.TextColor = Colors.White;
        _level.ValueChanged += (_, args) => _levelText.Text = $"{Math.Round(args.NewValue):0} dBFS";
        _bench.CheckedChanged += (_, _) => UpdateUi();
        _controlHardwareGain.CheckedChanged += (_, _) => UpdateUi();
        _deviceA.SelectedIndexChanged += (_, _) => UpdateUi();
        _deviceB.SelectedIndexChanged += (_, _) => UpdateUi();
        _mode.SelectedIndexChanged += (_, _) => UpdateUi();
        _refresh.Clicked += async (_, _) => await RunAsync(_service.RefreshAsync);
        _inspect.Clicked += async (_, _) => await RunAsync(() => _service.InspectAsync(Selected(_deviceA), Selected(_deviceB)));
        _start.Clicked += async (_, _) => await RunAsync(() => _service.StartAsync(CreateRequest()));
        _stop.Clicked += async (_, _) =>
        {
            // Stop stays available while a permission/probe/start operation is
            // awaiting completion; it must not use RunAsync's busy guard.
            try { await _service.StopAsync(); }
            catch (Exception ex) { await DisplayAlertAsync("Stop failed", ex.Message, "OK"); }
            UpdateUi();
        };
        _share.Clicked += async (_, _) => await RunAsync(_service.ShareReportAsync);
        _service.Changed += OnServiceChanged;

        var statusRow = new Grid
        {
            ColumnDefinitions = { new ColumnDefinition(GridLength.Auto), new ColumnDefinition(GridLength.Star) },
            ColumnSpacing = 8
        };
        statusRow.Add(_activity, 0, 0);
        statusRow.Add(_status, 1, 0);
        var title = new VerticalStackLayout
        {
            Spacing = 6,
            Margin = new Thickness(20, 14, 20, 8),
            Children =
            {
                Text("STF USB audio probe", 26, true),
                Text("Android 12+ · direct USB · 48 kHz", 13),
                statusRow
            }
        };
        var actions = TwoColumns(_refresh, _inspect);
        var levelGroup = new VerticalStackLayout
        {
            Spacing = 4,
            Children =
            {
                Text("Digital signal level", 17, true), _levelText, _level,
                Text("Peak sine amplitude, separate from DAC hardware gain. This is not a calibrated dB HL or SPL level.", 13)
            }
        };
        var hardwareGainGrid = new Grid
        {
            ColumnDefinitions = { new ColumnDefinition(GridLength.Auto), new ColumnDefinition(GridLength.Star) },
            ColumnSpacing = 8
        };
        hardwareGainGrid.Add(_controlHardwareGain, 0, 0);
        var hardwareGainLabel = Text("Temporarily set DAC hardware gain to 0 dB and unmute", 14, true);
        hardwareGainLabel.VerticalOptions = LayoutOptions.Center;
        hardwareGainGrid.Add(hardwareGainLabel, 1, 0);
        var benchGrid = new Grid
        {
            ColumnDefinitions = { new ColumnDefinition(GridLength.Auto), new ColumnDefinition(GridLength.Star) },
            ColumnSpacing = 8
        };
        benchGrid.Add(_bench, 0, 0);
        var benchLabel = Text("Bench test: no transducers worn", 14, true);
        benchLabel.VerticalOptions = LayoutOptions.Center;
        benchGrid.Add(benchLabel, 1, 0);

        var body = new VerticalStackLayout
        {
            Spacing = 14,
            Padding = new Thickness(20, 8, 20, 16),
            Children =
            {
                Text("Before testing: enable Developer options → Disable USB audio routing, then reconnect the DACs.", 13),
                actions,
                Card(new VerticalStackLayout
                {
                    Spacing = 5,
                    Children = { Text("Output A · 500 Hz", 18, true), _deviceA, _channelsA,
                        Text("Output B · 1000 Hz", 18, true), _deviceB, _channelsB,
                        Text("Choose separate USB paths. Two devices of the same model are supported.", 12) }
                }),
                TwoColumns(_mode, _duration),
                Card(levelGroup),
                Card(new VerticalStackLayout
                {
                    Spacing = 6,
                    Children = { Text("DAC hardware settings", 17, true), hardwareGainGrid, _hardwareModeText,
                        Text("The digital level above stays separate. With this option selected, the original DAC settings are restored when the test stops; any restoration failure is recorded in the report. Descriptor inspection does not change hardware settings.", 13) }
                }),
                benchGrid,
                Card(new VerticalStackLayout
                {
                    Spacing = 8,
                    Children = { Text("Live USB transfer counters", 17, true), _statusA, _statusB,
                        Text("Successful transfers do not establish output level or waveform accuracy. Measure both analogue outputs.", 12) }
                }),
                Card(new VerticalStackLayout
                {
                    Spacing = 6,
                    Children = { Text("Hardware settings at last test start", 17, true), _hardwareStatusA, _hardwareStatusB,
                        Text("Read during playback setup, not monitored continuously. Full control values and any read errors are in the report.", 12) }
                }),
                _share,
                Text("Diagnostic log", 17, true),
                _log
            }
        };
        var root = new Grid
        {
            RowDefinitions = { new RowDefinition(GridLength.Auto), new RowDefinition(GridLength.Star), new RowDefinition(GridLength.Auto) }
        };
        root.Add(title, 0, 0);
        root.Add(new ScrollView { Content = body }, 0, 1);
        var playback = TwoColumns(_start, _stop);
        playback.Margin = new Thickness(20, 8, 20, 12);
        root.Add(playback, 0, 2);
        Content = root;
        UpdateUi();
    }

    protected override async void OnAppearing()
    {
        base.OnAppearing();
        if (!_appeared)
        {
            _appeared = true;
            await RunAsync(_service.RefreshAsync);
        }
    }

    private ProbeRequest CreateRequest()
    {
        int[] seconds = { 5, 10, 20, 30 };
        return new ProbeRequest(Selected(_deviceA), Selected(_deviceB), _mode.SelectedIndex switch
        {
            1 => PlaybackSelection.A,
            2 => PlaybackSelection.B,
            _ => PlaybackSelection.Both
        }, ChannelMask(_channelsA), ChannelMask(_channelsB), Math.Round(_level.Value),
            seconds[Math.Clamp(_duration.SelectedIndex, 0, seconds.Length - 1)] * 1000, _bench.IsChecked,
            _controlHardwareGain.IsChecked);
    }

    private async Task RunAsync(Func<Task> action)
    {
        if (_pageBusy)
            return;
        _pageBusy = true;
        UpdateUi();
        try { await action(); }
        catch (OperationCanceledException) { }
        catch (Exception ex) { await DisplayAlertAsync("USB audio probe", ex.Message, "OK"); }
        finally
        {
            _pageBusy = false;
            UpdateUi();
        }
    }

    private void OnServiceChanged() => MainThread.BeginInvokeOnMainThread(UpdateUi);

    private void UpdateUi()
    {
        if (!ReferenceEquals(_shownDevices, _service.Devices))
        {
            string? oldA = Selected(_deviceA)?.DeviceName;
            string? oldB = Selected(_deviceB)?.DeviceName;
            _shownDevices = _service.Devices;
            var choices = _shownDevices.ToList();
            _deviceA.ItemsSource = choices;
            _deviceB.ItemsSource = choices;
            _deviceA.SelectedIndex = SelectIndex(choices, oldA, 0);
            _deviceB.SelectedIndex = SelectIndex(choices, oldB, choices.Count > 1 ? 1 : -1);
        }
        bool busy = _pageBusy || _service.IsBusy;
        bool idle = !busy && !_service.IsStreaming;
        _refresh.IsEnabled = idle;
        _inspect.IsEnabled = idle && (Selected(_deviceA) != null || Selected(_deviceB) != null);
        _share.IsEnabled = idle;
        _deviceA.IsEnabled = idle;
        _deviceB.IsEnabled = idle;
        _channelsA.IsEnabled = idle;
        _channelsB.IsEnabled = idle;
        _mode.IsEnabled = idle;
        _duration.IsEnabled = idle;
        _level.IsEnabled = idle;
        _controlHardwareGain.IsEnabled = idle;
        _bench.IsEnabled = idle;
        _start.IsEnabled = idle && _bench.IsChecked && SelectionValid();
        _stop.IsEnabled = _service.IsBusy || _service.IsStreaming;
        _activity.IsRunning = _service.IsBusy || _service.IsStreaming;
        _activity.IsVisible = _activity.IsRunning;
        _status.Text = _service.Status;
        _statusA.Text = _service.StatusA;
        _statusB.Text = _service.StatusB;
        _hardwareStatusA.Text = _service.HardwareStatusA;
        _hardwareStatusB.Text = _service.HardwareStatusB;
        _hardwareModeText.Text = _controlHardwareGain.IsChecked
            ? "For this test: hardware gain 0 dB and mute off, verified before playback."
            : "Hardware gain and mute are inherited without changes. Existing attenuation or mute may make the test inaudible.";
        string report = _service.Report;
        string tail = report.Length > 16000 ? "[Earlier entries are included in the shared report.]\n" + report[^16000..] : report;
        if (_log.Text != tail)
            _log.Text = tail;
    }

    private bool SelectionValid()
    {
        var a = Selected(_deviceA);
        var b = Selected(_deviceB);
        return _mode.SelectedIndex switch
        {
            1 => a != null,
            2 => b != null,
            _ => a != null && b != null && a.DeviceName != b.DeviceName
        };
    }

    private static int SelectIndex(List<UsbCandidate> devices, string? path, int fallback)
    {
        int found = path == null ? -1 : devices.FindIndex(x => x.DeviceName == path);
        return found >= 0 ? found : fallback >= 0 && fallback < devices.Count ? fallback : -1;
    }

    private static UsbCandidate? Selected(Picker picker) => picker.SelectedItem as UsbCandidate;
    private static int ChannelMask(Picker picker) => picker.SelectedIndex switch { 0 => 1, 1 => 2, _ => 3 };
    private static Picker DevicePicker(string title) => new()
    {
        Title = title, ItemDisplayBinding = new Binding(nameof(UsbCandidate.DisplayName)), FontSize = 14
    };
    private static Picker ChannelPicker() => new()
    {
        Title = "Analogue channels", ItemsSource = new[] { "Left channel only", "Right channel only", "Both channels" }, SelectedIndex = 2
    };
    private static Label Text(string text, double size = 14, bool bold = false) => new()
    {
        Text = text, FontSize = size, TextColor = Color.FromArgb("#213247"),
        FontAttributes = bold ? FontAttributes.Bold : FontAttributes.None
    };
    private static Button Button(string text, bool primary = false) => new()
    {
        Text = text, FontSize = 14, CornerRadius = 9, MinimumHeightRequest = 48,
        BackgroundColor = Color.FromArgb(primary ? "#176B8A" : "#E8EFF4"),
        TextColor = primary ? Colors.White : Color.FromArgb("#213247")
    };
    private static Border Card(View content) => new()
    {
        Content = content, Padding = 14, Stroke = Color.FromArgb("#D8E2EB"),
        StrokeShape = new RoundRectangle { CornerRadius = 12 }, BackgroundColor = Colors.White
    };
    private static Grid TwoColumns(View first, View second)
    {
        var grid = new Grid
        {
            ColumnDefinitions = { new ColumnDefinition(GridLength.Star), new ColumnDefinition(GridLength.Star) },
            ColumnSpacing = 10
        };
        grid.Add(first, 0, 0);
        grid.Add(second, 1, 0);
        return grid;
    }
}
