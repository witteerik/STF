// License
// This project is available free for noncommercial use under the PolyForm Noncommercial License 1.0.0.
// Commercial use requires a separate commercial license.See the `LICENSE` file for details.
// 
// Copyright (c) 2025 Erik Witte

using STFM.Pages;
using STFM.SpecializedViews.SSQ12;
using STFN.Core;
using System.Security.AccessControl;
using static STFN.Core.ResponseViewEvents;

namespace STFM.Views;

public partial class SpeechTestView : ContentView, IDrawable
{

    /// <summary>Raised after a USB startup failure; the host can return to its menu.</summary>
    public event EventHandler? InitializationFailed;
    SpeechTestProvider speechTestProvider = new SpeechTestProvider();

    bool TestIsInitiated;
    string selectedSpeechTestName = string.Empty;

    GuiLayoutStates currentGuiLayoutState = GuiLayoutStates.InitialState;
    GuiLayoutStates CurrentGuiLayoutState
    {
        get
        {
            return currentGuiLayoutState;
        }
        set
        {

            // Invalidate queued responses on stop, pause and test changes.
            if (value != currentGuiLayoutState) trialGeneration++;
            currentGuiLayoutState = value;
            TalkbackControl.IsEnabled = value != GuiLayoutStates.TestIsRunning;

            //Updating GUI controls that depend on this calue
            // Set IsEnabled values of controls

            switch (currentGuiLayoutState)
            {
                case GuiLayoutStates.InitialState:

                    NewTestBtn.IsEnabled = true;
                    SpeechTestPicker.IsEnabled = false;
                    SpeechMaterialPicker.IsEnabled = false;
                    TestOptionsGrid.IsEnabled = false;
                    if (CurrentTestOptionsView != null) { CurrentTestOptionsView.IsEnabled = false; }
                    StartTestBtn.IsEnabled = false;
                    PauseTestBtn.IsEnabled = false;
                    StopTestBtn.IsEnabled = false;
                    TestReponseGrid.IsEnabled = false;
                    TestResultGrid.IsEnabled = false;

                    // Also clearing selected test and speech material
                    SpeechTestPicker.SelectedItem = null;
                    SpeechMaterialPicker.SelectedItem = null;

                    SetLayoutConfiguration(LayoutConfiguration.Settings);

                    break;

                case GuiLayoutStates.TestSelection:

                    NewTestBtn.IsEnabled = true;
                    SpeechTestPicker.IsEnabled = true;
                    SpeechMaterialPicker.IsEnabled = false;
                    TestOptionsGrid.IsEnabled = false;
                    if (CurrentTestOptionsView != null) { CurrentTestOptionsView.IsEnabled = false; }
                    StartTestBtn.IsEnabled = false;
                    PauseTestBtn.IsEnabled = false;
                    StopTestBtn.IsEnabled = false;
                    TestReponseGrid.IsEnabled = false;
                    TestResultGrid.IsEnabled = false;

                    SetLayoutConfiguration(LayoutConfiguration.Settings);

                    break;

                case GuiLayoutStates.SpeechMaterialSelection:

                    NewTestBtn.IsEnabled = false;
                    SpeechTestPicker.IsEnabled = true;
                    SpeechMaterialPicker.IsEnabled = true;
                    TestOptionsGrid.IsEnabled = false;
                    if (CurrentTestOptionsView != null) { CurrentTestOptionsView.IsEnabled = false; }
                    StartTestBtn.IsEnabled = false;
                    PauseTestBtn.IsEnabled = false;
                    StopTestBtn.IsEnabled = false;
                    TestReponseGrid.IsEnabled = false;
                    TestResultGrid.IsEnabled = false;

                    SetLayoutConfiguration(LayoutConfiguration.Settings);

                    break;


                case GuiLayoutStates.TestOptions_StartButton_TestResultsOnForm:

                    NewTestBtn.IsEnabled = false;
                    SpeechTestPicker.IsEnabled = true;
                    //SpeechMaterialPicker.IsEnabled = true; // Leaving this unchanged as it might be enabled or not depending on if the speech material was selected manually
                    //SpeechMaterialPicker.IsEnabled = false;
                    TestOptionsGrid.IsEnabled = true;
                    if (CurrentTestOptionsView != null) { CurrentTestOptionsView.IsEnabled = true; }
                    StartTestBtn.IsEnabled = true;
                    PauseTestBtn.IsEnabled = false;
                    StopTestBtn.IsEnabled = false;
                    TestReponseGrid.IsEnabled = false;
                    TestResultGrid.IsEnabled = true;

                    SetLayoutConfiguration(LayoutConfiguration.Settings_Result_Response);

                    break;


                case GuiLayoutStates.TestOptions_StartButton_TestResultsOffForm:

                    NewTestBtn.IsEnabled = false;
                    SpeechTestPicker.IsEnabled = true;
                    //SpeechMaterialPicker.IsEnabled = true; // Leaving this unchanged as it might be enabled or not depending on if the speech material was selected manually
                    //SpeechMaterialPicker.IsEnabled = false;
                    TestOptionsGrid.IsEnabled = true;
                    if (CurrentTestOptionsView != null) { CurrentTestOptionsView.IsEnabled = true; }
                    StartTestBtn.IsEnabled = true;
                    PauseTestBtn.IsEnabled = false;
                    StopTestBtn.IsEnabled = false;
                    TestReponseGrid.IsEnabled = false;
                    TestResultGrid.IsEnabled = false;

                    SetLayoutConfiguration(LayoutConfiguration.Settings_Response);

                    break;
                case GuiLayoutStates.TestIsRunning:

                    NewTestBtn.IsEnabled = false;
                    SpeechTestPicker.IsEnabled = false;
                    SpeechMaterialPicker.IsEnabled = false;
                    TestOptionsGrid.IsEnabled = false;
                    if (CurrentTestOptionsView != null) { CurrentTestOptionsView.IsEnabled = false; }
                    StartTestBtn.IsEnabled = false;
                    if (CurrentSpeechTest.SupportsManualPausing) { PauseTestBtn.IsEnabled = true; }
                    StopTestBtn.IsEnabled = true;
                    TestReponseGrid.IsEnabled = true;
                    TestResultGrid.IsEnabled = true;

                    if (CurrentSpeechTest != null)
                    {
                        if (CurrentSpeechTest.IsFreeRecall)
                        {
                            if (HasExternalResultsView)
                            {
                                SetLayoutConfiguration(LayoutConfiguration.Settings_Response);
                            }
                            else
                            {
                                SetLayoutConfiguration(LayoutConfiguration.Settings_Result_Response);
                            }
                        }
                        else
                        {
                            SetLayoutConfiguration(LayoutConfiguration.Response);
                        }
                    }

                    break;
                case GuiLayoutStates.TestIsPaused:

                    NewTestBtn.IsEnabled = false;
                    SpeechTestPicker.IsEnabled = false;
                    SpeechMaterialPicker.IsEnabled = false;
                    TestOptionsGrid.IsEnabled = false;
                    if (CurrentTestOptionsView != null) { CurrentTestOptionsView.IsEnabled = false; }
                    StartTestBtn.IsEnabled = true;
                    PauseTestBtn.IsEnabled = false;
                    StopTestBtn.IsEnabled = true;
                    TestReponseGrid.IsEnabled = true;
                    TestResultGrid.IsEnabled = true;

                    // Not changing LayoutConfiguration here

                    break;
                case GuiLayoutStates.TestIsStopped:

                    // Set IsEnabled values of controls
                    NewTestBtn.IsEnabled = true;
                    SpeechTestPicker.IsEnabled = false;
                    SpeechMaterialPicker.IsEnabled = false;
                    TestOptionsGrid.IsEnabled = false;
                    if (CurrentTestOptionsView != null) { CurrentTestOptionsView.IsEnabled = false; }
                    StartTestBtn.IsEnabled = false;
                    PauseTestBtn.IsEnabled = false;
                    StopTestBtn.IsEnabled = false;
                    TestReponseGrid.IsEnabled = false;
                    TestResultGrid.IsEnabled = true;

                    if (CurrentSpeechTest != null)
                    {
                        if (CurrentSpeechTest.IsFreeRecall)
                        {
                            if (HasExternalResultsView)
                            {
                                SetLayoutConfiguration(LayoutConfiguration.Settings_Response);
                            }
                            else
                            {
                                SetLayoutConfiguration(LayoutConfiguration.Settings_Result_Response);
                            }
                        }
                        else
                        {
                            SetLayoutConfiguration(LayoutConfiguration.Settings_Result_Response);
                        }
                    }
                    else
                    {
                        SetLayoutConfiguration(LayoutConfiguration.Settings_Result);
                    }

                    break;
                default:
                    break;
            }


            // Also updates any other dependent controls
            if (CurrentTestResultsView != null)
            {
                CurrentTestResultsView.SetGuiLayoutState(currentGuiLayoutState);
            }

        }
    }

    public enum GuiLayoutStates
    {
        InitialState,
        TestSelection,
        SpeechMaterialSelection,
        TestOptions_StartButton_TestResultsOnForm,
        TestOptions_StartButton_TestResultsOffForm,
        TestIsRunning,
        TestIsPaused,
        TestIsStopped
    }

    ResponseView CurrentResponseView;
    TestResultsView CurrentTestResultsView;
    Window? CurrentExternalTestResultWindow;

    string SelectedSpeechMaterialName = "";

    SpeechTest CurrentSpeechTest
    {
        get { return SharedSpeechTestObjects.CurrentSpeechTest; }
        set { SharedSpeechTestObjects.CurrentSpeechTest = value; }
    }

    AudioSystemSpecification SelectedTransducers = null;

    private string[] availableTests;

    RowDefinition originalBottomPanelHeight = null;
    ColumnDefinition originalLeftPanelWidth = null;
    View CurrentTestOptionsView = null;

    private List<IDispatcherTimer> testTrialEventTimerList = null;

    public SpeechTestView(SpeechTestProvider speechTestProvider)
    {
        InitializeComponent();

        // Referencing the speechTestProvider 
        this.speechTestProvider = speechTestProvider;

        //MyAudiogramView.Audiogram.Areas.Add(new Area()
        //{
        //    Color = Colors.Turquoise,
        //    XValues = new[] { 250F, 1000F, 4000F, 6000F },
        //    YValuesLower = new[] { 20F, 30F, 35F, 40F },
        //    YValuesUpper = new[] { 40F, 50F, 60F, 70F }
        //});

        //TestResultGrid.BackgroundColor = Color.FromRgb(40, 40, 40);

        Initialize();

    }

    async void Initialize()
    {

        // Initializing STFM if not already done
        if (STFM.StfmBase.IsInitialized == false)
        {
            // Initializing STFM
            await STFM.StfmBase.InitializeSTFM(AudioSystemSpecification.MediaPlayerTypes.Default);
            if (!STFM.StfmBase.IsInitialized)
            {
                IsEnabled = false;
                if (Globals.StfBase.CurrentMediaPlayerType == AudioSystemSpecification.MediaPlayerTypes.AndroidUsb)
                {
                    // Constructor initialization may finish before the host subscribes.
                    Dispatcher.Dispatch(() => InitializationFailed?.Invoke(this, EventArgs.Empty));
                }
                return;
            }

            // Selecting transducer
            var LocalAvailableTransducers = Globals.StfBase.AvaliableAudioSystemSpecifications;
            if (LocalAvailableTransducers.Count == 0)
            {
                await Messager.MsgBoxAsync("Unable to start the application since no sound transducers could be found!", Messager.MsgBoxStyle.Critical, "No transducers found");
                Messager.RequestCloseApp();
            }

            if (UpdateSoundPlayerSettings() == false)
            {
                await Messager.MsgBoxAsync("Unable to start the player using the selected transducer (probably the selected output device doesn't have enough output channels?)!", Messager.MsgBoxStyle.Exclamation, "Sound player failure");
                Messager.RequestCloseApp();
            }
        }

        Globals.StfBase.LoadAvailableSpeechMaterialSpecifications();
        var STF_AvailableSpeechMaterials = Globals.StfBase.AvailableSpeechMaterials;
        if (STF_AvailableSpeechMaterials.Count == 0)
        {
            await Messager.MsgBoxAsync("Unable to load any speech materials.\n\n Unable to start the application. Press OK to close.", Messager.MsgBoxStyle.Exclamation);
            Messager.RequestCloseApp();
        }
        foreach (SpeechMaterialSpecification speechMaterial in STF_AvailableSpeechMaterials)
        {
            SpeechMaterialPicker.Items.Add(speechMaterial.Name);
        }


        var STF_AvailableTests = Globals.StfBase.AvailableTests;
        if (STF_AvailableTests == null)
        {
            await Messager.MsgBoxAsync("Unable to locate the 'AvailableTests.txt' text file.\n\n Unable to start the application. Press OK to close.", Messager.MsgBoxStyle.Exclamation);
            Messager.RequestCloseApp();
        }
        else
        {

            availableTests = STF_AvailableTests.ToArray();
        }

        CurrentGuiLayoutState = GuiLayoutStates.InitialState;


        foreach (string test in availableTests)
        {
            SpeechTestPicker.Items.Add(test);
        }

        SetShowTalkbackPanel();

        switch (SharedSpeechTestObjects.GuiLanguage)
        {
            case STFN.Core.Utils.EnumCollection.Languages.Swedish:
                TalkbackGainTitle_Span.Text = "Tal till patient  ";
                NewTestBtn.Text = "Nytt test";
                SpeechTestPicker.Title = "Välj ett test";
                StartTestBtn.Text = "Start";
                PauseTestBtn.Text = "Paus";
                StopTestBtn.Text = "Avbryt test";
                break;
            default:
                TalkbackGainTitle_Span.Text = "Talk-forward  ";
                NewTestBtn.Text = "New test";
                SpeechTestPicker.Title = "Select a test";
                StartTestBtn.Text = "Start";
                PauseTestBtn.Text = "Pause";
                StopTestBtn.Text = "Abort test";
                break;
        }

        // Setting the default talk-forward gain
        TalkbackGain = 0;

        // Views the settings view
        //SetLayoutConfiguration(LayoutConfiguration.Settings);

    }

    #region Region_panels_show_hide

    private void SetShowTalkbackPanel()
    {

        // Directing the call to the main thread if not already on the main thread
        ///  if (MainThread.IsMainThread == false) { MethodBase currentMethod = MethodBase.GetCurrentMethod(); MainThread.BeginInvokeOnMainThread(() => { currentMethod.Invoke(this, null); }); return; }

        if (Globals.StfBase.SoundPlayer.SupportsTalkBack == true)
        {
            TalkbackControl.IsVisible = true;

            // Correcting for the presence of the talkback control
            TestSettingsGrid.SetRowSpan(TestOptionsGrid, 1);
        }
        else
        {
            TalkbackControl.IsVisible = false;

            // Correcting for the absence of the talkback control
            TestSettingsGrid.SetRowSpan(TestOptionsGrid, 2);
        }
    }


    private bool HasExternalResultsView = false;

    private enum LayoutConfiguration
    {
        Settings,
        Response,
        Settings_Response,
        Settings_Result,
        Response_Result,
        Settings_Result_Response,
    }


    LayoutConfiguration currentLayoutConfiguration = LayoutConfiguration.Settings;

    private void SetLayoutConfiguration(LayoutConfiguration layoutConfiguration)
    {

        // Keep the three XAML children attached. In particular, do not detach
        // the picker from its Android handler while its dialog is dismissing.
        void Place(Grid panel, int column, int row, int width, int height)
        {
            MainSpeechTestGrid.SetColumn(panel, column);
            MainSpeechTestGrid.SetRow(panel, row);
            MainSpeechTestGrid.SetColumnSpan(panel, width);
            MainSpeechTestGrid.SetRowSpan(panel, height);
        }

        TestSettingsGrid.IsVisible = layoutConfiguration is not (LayoutConfiguration.Response or LayoutConfiguration.Response_Result);
        if (!TestSettingsGrid.IsVisible) InactivateTalkback();
        TestResultGrid.IsVisible = layoutConfiguration is LayoutConfiguration.Settings_Result or
            LayoutConfiguration.Response_Result or LayoutConfiguration.Settings_Result_Response;
        TestReponseGrid.IsVisible = layoutConfiguration is not (LayoutConfiguration.Settings or LayoutConfiguration.Settings_Result);

        if (TestSettingsGrid.IsVisible)
            Place(TestSettingsGrid, 0, 0, layoutConfiguration == LayoutConfiguration.Settings ? 2 : 1, 2);

        switch (layoutConfiguration)
        {
            case LayoutConfiguration.Response:
                Place(TestReponseGrid, 0, 0, 2, 2);
                break;
            case LayoutConfiguration.Settings_Response:
                Place(TestReponseGrid, 1, 0, 1, 2);
                break;
            case LayoutConfiguration.Settings_Result:
                Place(TestResultGrid, 1, 0, 1, 2);
                break;
            case LayoutConfiguration.Response_Result:
                Place(TestResultGrid, 0, 0, 2, 1);
                Place(TestReponseGrid, 0, 1, 2, 1);
                break;
            case LayoutConfiguration.Settings_Result_Response:
                Place(TestResultGrid, 1, 0, 1, 1);
                Place(TestReponseGrid, 1, 1, 1, 1);
                break;
        }

        currentLayoutConfiguration = layoutConfiguration;

    }


    public void OnEnterFullScreenMode(Object sender, EventArgs e)
    {
        SetLayoutConfiguration(LayoutConfiguration.Response);
    }

    public void OnExitFullScreenMode(Object sender, EventArgs e)
    {
        SetLayoutConfiguration(LayoutConfiguration.Settings_Response);
    }

    #endregion

    #region Button_clicks

    private void NewTestBtn_Clicked(object sender, EventArgs e)
    {

        NewTest();


        return;
        // Temporary code to test the TSFC response window
        //ContentPage TempContentPage = new ContentPage();
        //TempContentPage.Content = new ResponseView_TSFC();
        //CurrentExternalTestResultWindow = new Window(TempContentPage);
        //CurrentExternalTestResultWindow.Title = "Temporary page";
        //CurrentExternalTestResultWindow.Height = 240;
        //CurrentExternalTestResultWindow.Width = 1200;
        //Application.Current.OpenWindow(CurrentExternalTestResultWindow);
        //HasExternalResultsView = true;


    }

    private async void StartTestBtn_Clicked(object? sender, EventArgs? e)
    {

        //IHearProtocolB4SpeechTest_II TempObject = (IHearProtocolB4SpeechTest_II)CurrentSpeechTest;
        //TempObject.TestListCombinations();

        await StartTestAsync();
    }

    private void PauseTestBtn_Clicked(object? sender, EventArgs? e)
    {
        PauseTest();
    }

    private void StopTestBtn_Clicked(object? sender, EventArgs? e)
    {
        FinalizeTest(true);
    }

    #endregion

    #region Test_setup

    private void CloseExtraWindows()
    {
        // A detached view has no Window. Never close the app's main window
        // or windows created by other features.
        var results = CurrentExternalTestResultWindow;
        CurrentExternalTestResultWindow = null;
        if (results is not null && results != Window && Application.Current is { } app &&
            app.Windows.Contains(results))
            app.CloseWindow(results);
    }

    private void NewTest()
    {

        // Directing the call to the main thread if not already on the main thread
        /// if (MainThread.IsMainThread == false) { MethodBase currentMethod = MethodBase.GetCurrentMethod(); MainThread.BeginInvokeOnMainThread(() => { currentMethod.Invoke(this, null); }); return; }

        // Stop talk-forward
        InactivateTalkback();

        // Setting TestIsInitiated to false to allow starting a new test
        TestIsInitiated = false;

        // Restting HasExternalResultsView 
        HasExternalResultsView = false;

        // Clearing the test-results view
        TestResultGrid.Children.Clear();
        if (CurrentTestResultsView != null)
        {
            CurrentTestResultsView = null;
        }

        CloseExtraWindows();

        // Setting layout
        //SetLayoutConfiguration(LayoutConfiguration.Settings);

        // Resets the text on the start button, as this may have been changed if test was paused.
        switch (SharedSpeechTestObjects.GuiLanguage)
        {
            case STFN.Core.Utils.EnumCollection.Languages.Swedish:
                StartTestBtn.Text = "Start";
                break;
            default:
                StartTestBtn.Text = "Start";
                break;
        }

        TestOptionsGrid.Children.Clear();

        // Set IsEnabled values of controls
        TestReponseGrid.Children.Clear();
        //TestOptionsGrid.IsVisible = false;

        CurrentGuiLayoutState = GuiLayoutStates.TestSelection;

        // Deselecting previous test
        SpeechTestPicker.SelectedIndex = -1;

    }


    private int selectionVersion;

    internal static void TraceSelection(string message)
    {
#if ANDROID
        Android.Util.Log.Info("STF.Selection", message);
#else
        System.Diagnostics.Debug.WriteLine(message);
#endif
    }

    void OnSpeechTestPickerSelectedItemChanged(object sender, EventArgs e)
    {
        int version = ++selectionVersion;
        if (SpeechTestPicker.SelectedItem is not string name)
        {
            if (CurrentSpeechTest != null)
                CurrentSpeechTest.TransducersChanged -= UpdateSoundPlayerSettings;
            return;
        }

        StartTestBtn.IsEnabled = false;
#if ANDROID
        TraceSelection("Picker selection queued");
        // Finish the native picker callback before constructing the new controls.
        Dispatcher.Dispatch(() =>
        {
            if (version == selectionVersion && IsLoaded && Equals(SpeechTestPicker.SelectedItem, name))
                SelectTest(name);
        });
#else
        SelectTest(name);
#endif
    }

    private void SelectTest(string name)
    {
        var clock = System.Diagnostics.Stopwatch.StartNew();
        TraceSelection($"Starting {name}");
        try
        {
            if (CurrentSpeechTest != null)
            {
                // Unsubscribing the event that updates the sound player settings when transducer is changed
                CurrentSpeechTest.TransducersChanged -= UpdateSoundPlayerSettings;

                // Note that if, in the future, different audio formats will exist within the same SpeechMaterial, a SpeechMaterialChanged Event will also have to be implemented.
            }

            CloseExtraWindows();

            // Restting HasExternalResultsView
            HasExternalResultsView = false;

            // Stop talk-forward
            InactivateTalkback();

            // Clearing the test-results view
            TestResultGrid.Children.Clear();
            if (CurrentTestResultsView != null)
            {
                CurrentTestResultsView = null;
            }

            if (name != "SSQ12")
            {
                SelectedTransducers ??= Globals.StfBase.AvaliableAudioSystemSpecifications.FirstOrDefault(t => t.CanPlay)
                    ?? throw new InvalidOperationException("No configured transducer can play on the connected audio device.");
            }

            selectedSpeechTestName = name;

            switch (selectedSpeechTestName)
            {

                case "SSQ12":

                    TestOptionsGrid.Children.Clear();
                    CurrentSpeechTest = null;
                    CurrentTestOptionsView = null;

                    SetLayoutConfiguration(LayoutConfiguration.Settings_Response);
                    StartTestBtn.IsEnabled = false;

                    var SSQ12View = new SSQ12_MainView();
                    TestReponseGrid.Children.Add(SSQ12View);

                    TestReponseGrid.IsEnabled = true;

                    SSQ12View.EnterFullScreenMode -= OnEnterFullScreenMode;
                    SSQ12View.ExitFullScreenMode -= OnExitFullScreenMode;
                    SSQ12View.EnterFullScreenMode += OnEnterFullScreenMode;
                    SSQ12View.ExitFullScreenMode += OnExitFullScreenMode;

                    NewTestBtn.IsEnabled = true;
                    SpeechTestPicker.IsEnabled = false;
                    TestOptionsGrid.IsEnabled = false;

                    // Returns right here to skip test-related adjustments
                    return;


                case "User-operated audiometry":

                    TestOptionsGrid.Children.Clear();
                    CurrentSpeechTest = null;
                    CurrentTestOptionsView = null;

                    // Updating settings needed for the loaded test
                    Globals.StfBase.SoundPlayer.ChangePlayerSettings(SelectedTransducers.ParentAudioApiSettings, 48000, 32, STFN.Core.Audio.Formats.WaveFormat.WaveFormatEncodings.IeeeFloatingPoints, 0.1, SelectedTransducers.Mixer, ReOpenStream: true, ReStartStream: true);

                    SetLayoutConfiguration(LayoutConfiguration.Settings_Response);
                    StartTestBtn.IsEnabled = false;

                    // Instantiating a UoPta
                    STFN.Core.UoPta CurrentPtaTest = new UoPta();

                    var UoAudiometerView = new UoAudView(CurrentPtaTest);
                    TestReponseGrid.Children.Add(UoAudiometerView);

                    TestReponseGrid.IsEnabled = true;

                    UoAudiometerView.EnterFullScreenMode -= OnEnterFullScreenMode;
                    UoAudiometerView.ExitFullScreenMode -= OnExitFullScreenMode;
                    UoAudiometerView.EnterFullScreenMode += OnEnterFullScreenMode;
                    UoAudiometerView.ExitFullScreenMode += OnExitFullScreenMode;

                    NewTestBtn.IsEnabled = true;
                    SpeechTestPicker.IsEnabled = false;
                    TestOptionsGrid.IsEnabled = false;

                    // Returns right here to skip test-related adjustments
                    return;

                case "User-operated audiometry (screening)":

                    TestOptionsGrid.Children.Clear();
                    CurrentSpeechTest = null;
                    CurrentTestOptionsView = null;

                    // Updating settings needed for the loaded test
                    Globals.StfBase.SoundPlayer.ChangePlayerSettings(SelectedTransducers.ParentAudioApiSettings, 48000, 32, STFN.Core.Audio.Formats.WaveFormat.WaveFormatEncodings.IeeeFloatingPoints, 0.1, SelectedTransducers.Mixer, ReOpenStream: true, ReStartStream: true);

                    SetLayoutConfiguration(LayoutConfiguration.Settings_Response);
                    StartTestBtn.IsEnabled = false;

                    // Instantiating a UoPta with screening settings
                    STFN.Core.UoPta CurrentScreeningPtaTest = new UoPta(PtaTestProtocol: UoPta.PtaTestProtocols.SAME96_Screening);

                    var ScreeningUoAudiometerView = new UoAudView(CurrentScreeningPtaTest);
                    TestReponseGrid.Children.Add(ScreeningUoAudiometerView);

                    TestReponseGrid.IsEnabled = true;

                    ScreeningUoAudiometerView.EnterFullScreenMode -= OnEnterFullScreenMode;
                    ScreeningUoAudiometerView.ExitFullScreenMode -= OnExitFullScreenMode;
                    ScreeningUoAudiometerView.EnterFullScreenMode += OnEnterFullScreenMode;
                    ScreeningUoAudiometerView.ExitFullScreenMode += OnExitFullScreenMode;

                    NewTestBtn.IsEnabled = true;
                    SpeechTestPicker.IsEnabled = false;
                    TestOptionsGrid.IsEnabled = false;

                    // Returns right here to skip test-related adjustments
                    return;

                case "Screening audiometer":

                    TestOptionsGrid.Children.Clear();
                    CurrentSpeechTest = null;
                    CurrentTestOptionsView = null;

                    // Updating settings needed for the loaded test
                    Globals.StfBase.SoundPlayer.ChangePlayerSettings(SelectedTransducers.ParentAudioApiSettings, 48000, 32, STFN.Core.Audio.Formats.WaveFormat.WaveFormatEncodings.IeeeFloatingPoints, 0.1, SelectedTransducers.Mixer, ReOpenStream: true, ReStartStream: true);

                    SetLayoutConfiguration(LayoutConfiguration.Settings_Response);
                    StartTestBtn.IsEnabled = false;

                    var audioMeterView = new ScreeningAudiometerView();
                    TestReponseGrid.Children.Add(audioMeterView);

                    TestReponseGrid.IsEnabled = true;

                    audioMeterView.EnterFullScreenMode -= OnEnterFullScreenMode;
                    audioMeterView.ExitFullScreenMode -= OnExitFullScreenMode;
                    audioMeterView.EnterFullScreenMode += OnEnterFullScreenMode;
                    audioMeterView.ExitFullScreenMode += OnExitFullScreenMode;

                    NewTestBtn.IsEnabled = true;
                    SpeechTestPicker.IsEnabled = false;
                    TestOptionsGrid.IsEnabled = false;

                    // Returns right here to skip test-related adjustments
                    return;

                //break;

                case "Screening audiometer (Calibration mode)":

                    TestOptionsGrid.Children.Clear();
                    CurrentSpeechTest = null;
                    CurrentTestOptionsView = null;

                    // Updating settings needed for the loaded test
                    Globals.StfBase.SoundPlayer.ChangePlayerSettings(SelectedTransducers.ParentAudioApiSettings, 48000, 32, STFN.Core.Audio.Formats.WaveFormat.WaveFormatEncodings.IeeeFloatingPoints, 0.1, SelectedTransducers.Mixer, ReOpenStream: true, ReStartStream: true);

                    SetLayoutConfiguration(LayoutConfiguration.Settings_Response);

                    StartTestBtn.IsEnabled = false;

                    var audiometerCalibView = new ScreeningAudiometerView();
                    audiometerCalibView.GotoCalibrationMode();
                    TestReponseGrid.Children.Add(audiometerCalibView);

                    TestReponseGrid.IsEnabled = true;

                    audiometerCalibView.EnterFullScreenMode -= OnEnterFullScreenMode;
                    audiometerCalibView.ExitFullScreenMode -= OnExitFullScreenMode;
                    audiometerCalibView.EnterFullScreenMode += OnEnterFullScreenMode;
                    audiometerCalibView.ExitFullScreenMode += OnExitFullScreenMode;

                    NewTestBtn.IsEnabled = true;
                    SpeechTestPicker.IsEnabled = false;
                    TestOptionsGrid.IsEnabled = false;

                    // Returns right here to skip test-related adjustments
                    return;
                                
                default:

                    if (speechTestProvider != null)
                    {

                        var SpeechTestInitiator = speechTestProvider.GetSpeechTestInitiator(selectedSpeechTestName);

                        if (SpeechTestInitiator != null)
                        {

                            TraceSelection("Options and results created");
                            //Auto-picking the selected value in SpeechMaterialPicker
                            if (SpeechTestInitiator.SelectedSpeechMaterialName != "")
                            {
                                SpeechMaterialPicker.SelectedItem = SpeechTestInitiator.SelectedSpeechMaterialName;
                            }

                            // Speech test
                            // Note that CurrentSpeechTest set indirectly by a call from within SpeechTestInitiator.GetSpeechTestInitiator by setting the value of SharedSpeechTestObjects.CurrentSpeechTest (which refers to the same object as CurrentSpeechTest)
                            if (CurrentSpeechTest != null)
                            {
                                // Adding the event handler that listens for transducer changes (but unsubscribing first to avoid multiple subscriptions)
                                CurrentSpeechTest.TransducersChanged -= UpdateSoundPlayerSettings;
                                CurrentSpeechTest.TransducersChanged += UpdateSoundPlayerSettings;
                            }

                            // Test options
                            TestOptionsGrid.Children.Clear();
                            if (SpeechTestInitiator.TestOptionsView != null)
                            {
                                var newOptionsHintTestView = SpeechTestInitiator.TestOptionsView;
                                TestOptionsGrid.Children.Add(newOptionsHintTestView);
                                CurrentTestOptionsView = newOptionsHintTestView;
                            }

                            //Test result view
                            TestResultGrid.Children.Clear();
                            if (SpeechTestInitiator.TestResultsView != null)
                            {
                                // Getting the test result view
                                CurrentTestResultsView = SpeechTestInitiator.TestResultsView;

                                // Putting the test result view in either in the current window or in an extra/new window
                                HasExternalResultsView = SpeechTestInitiator.UseExtraWindow;
                                if (HasExternalResultsView)
                                {

                                    TestResultPage NewTestResultPage = new TestResultPage(ref CurrentTestResultsView);
                                    CurrentExternalTestResultWindow = new Window(NewTestResultPage);
                                    CurrentExternalTestResultWindow.Title = SpeechTestInitiator.ExtraWindowTitle;
                                    CurrentExternalTestResultWindow.Height = SpeechTestInitiator.ExtraWindowHeight;
                                    CurrentExternalTestResultWindow.Width = SpeechTestInitiator.ExtraWindowWidth;
                                    Application.Current.OpenWindow(CurrentExternalTestResultWindow);

                                }
                                else
                                {
                                    TestResultGrid.Children.Add(CurrentTestResultsView);
                                }

                                CurrentTestResultsView.StartedFromTestResultView += StartTestBtn_Clicked;
                                CurrentTestResultsView.StoppedFromTestResultView += StopTestBtn_Clicked;
                                CurrentTestResultsView.PausedFromTestResultView += PauseTestBtn_Clicked;

                            }

                            TraceSelection("Configuring audio");
                            if (!UpdateSoundPlayerSettings())
                                throw new InvalidOperationException("Check the selected transducer and media set.");

                            CurrentGuiLayoutState = SpeechTestInitiator.GuiLayoutState;


                        }
                        else
                        {
                            switch (SharedSpeechTestObjects.GuiLanguage)
                            {
                                case STFN.Core.Utils.EnumCollection.Languages.Swedish:
                                    Messager.MsgBox("Det valda testet kunde inte skapas!", Messager.MsgBoxStyle.Information, "Test saknas");
                                    break;
                                default:
                                    Messager.MsgBox("The selected test could not be created!", Messager.MsgBoxStyle.Information, "Missing test");
                                    break;
                            }
                            TestOptionsGrid.Children.Clear();
                            CurrentGuiLayoutState = GuiLayoutStates.InitialState;
                            return;
                        }

                    }
                    else
                    {
                        Messager.MsgBox("The speech test provider is null. This is likely a bug!", Messager.MsgBoxStyle.Information, "An error has occurred!");
                    }

                    break;
            }
            TraceSelection($"Selection completed in {clock.ElapsedMilliseconds} ms");
        }
        catch (Exception ex)
        {
            // Recover at the selection boundary. Do not start a partially configured test.
#if ANDROID
            Android.Util.Log.Error("STF.Selection", $"Selection failed after {clock.ElapsedMilliseconds} ms: {ex}");
#else
            System.Diagnostics.Debug.WriteLine(ex);
#endif
            if (CurrentSpeechTest != null)
                CurrentSpeechTest.TransducersChanged -= UpdateSoundPlayerSettings;
            CloseExtraWindows();
            CurrentSpeechTest = null;
            CurrentTestOptionsView = null;
            CurrentTestResultsView = null;
            TestOptionsGrid.Children.Clear();
            TestResultGrid.Children.Clear();
            TestReponseGrid.Children.Clear();
            CurrentGuiLayoutState = GuiLayoutStates.TestSelection;
            SpeechTestPicker.SelectedIndex = -1;
            SpeechMaterialPicker.SelectedIndex = -1;
            Messager.MsgBox($"Could not open {name}. {ex.GetBaseException().Message}",
                Messager.MsgBoxStyle.Exclamation, "Speech test setup");
        }
    }

    void SpeechMaterial_Picker_SelectedIndexChanged(object sender, EventArgs e)
    {

        // Stop talk-forward
        InactivateTalkback();

        var picker = (Picker)sender;
        var selectedItem = picker.SelectedItem;

        SelectedSpeechMaterialName = (string)selectedItem;

        bool success = true;

        // Here we should have options depending on which test is selected

        switch (selectedSpeechTestName)
        {

            //case "Talaudiometri":

            //    // Assigning a new SpeechTest to the options
            //    CurrentSpeechTest = new SpeechAudiometryTest(SelectedSpeechMaterialName);

            //    // Adding the event handlar that listens for transducer changes (but unsubscribing first to avoid multiple subscriptions)
            //            CurrentSpeechTest.TransducersChanged -= UpdateSoundPlayerSettings;
            //CurrentSpeechTest.TransducersChanged += UpdateSoundPlayerSettings;

            //    // Testoptions
            //    TestOptionsGrid.Children.Clear();
            //    var newOptionsSpeechAudiometryTestView = new OptionsViewAll(CurrentSpeechTest);
            //    TestOptionsGrid.Children.Add(newOptionsSpeechAudiometryTestView);
            //    CurrentTestOptionsView = newOptionsSpeechAudiometryTestView;

            //    break;

            default:
                TestOptionsGrid.Children.Clear();
                success = false;
                break;
        }

        // This is not necessary since UpdateSoundPlayerSettings is called on an event chain that starts from selecting transcuder in the SpeechTest
        //if (UpdateSoundPlayerSettings() == false)
        //{
        //    success = false;
        //}


        if (success)
        {

            CurrentGuiLayoutState = GuiLayoutStates.TestOptions_StartButton_TestResultsOnForm;

        }

    }

    private void UpdateSoundPlayerSettings(object? sender, EventArgs? e)
    {
        UpdateSoundPlayerSettings();
    }

    private bool UpdateSoundPlayerSettings()
    {

        InactivateTalkback();
        // Updating settings needed for the loaded test 
        if (CurrentSpeechTest != null)
        {

            // Getting the selected transducer from the current speech test
            SelectedTransducers = CurrentSpeechTest.Transducers;

            if (SelectedTransducers?.CanPlay == true)
            {
                var argAudioApiSettings = SelectedTransducers.ParentAudioApiSettings;
                var argMixer = SelectedTransducers.Mixer;
                var mediaSets = CurrentSpeechTest.AvailableMediasets;
                if (mediaSets.Count == 0) return false;
                Globals.StfBase.SoundPlayer.ChangePlayerSettings(argAudioApiSettings,
                    mediaSets[0].WaveFileSampleRate, mediaSets[0].WaveFileBitDepth, mediaSets[0].WaveFileEncoding,
                    CurrentSpeechTest.SoundOverlapDuration, Mixer: argMixer, ReOpenStream: true, ReStartStream: true);
                SelectedTransducers.Mixer = argMixer;
            }
            else
            {
                Messager.MsgBox("The sound player cannot play with the selected speech test and transducer!", Messager.MsgBoxStyle.Critical, "Sound player unable to play");
                return false;
            }
        }
        else
        {

            // Checking that there are any transducers
            var LocalAvailableTransducers = Globals.StfBase.AvaliableAudioSystemSpecifications;
            if (LocalAvailableTransducers.Count == 0)
            {
                Messager.MsgBox("Unable to start the sound player since no sound transducers could be found!", Messager.MsgBoxStyle.Critical, "No transducers found");
                return false;
            }

            // Selecting the the first transducer as default
            SelectedTransducers = LocalAvailableTransducers[0];
            if (SelectedTransducers.CanPlay == true)
            {
                // (At this stage the sound player will be started, if not already done.)
                var argAudioApiSettings = SelectedTransducers.ParentAudioApiSettings;
                var argMixer = SelectedTransducers.Mixer;
                Globals.StfBase.SoundPlayer.ChangePlayerSettings(argAudioApiSettings, 48000, 32, STFN.Core.Audio.Formats.WaveFormat.WaveFormatEncodings.IeeeFloatingPoints, 0.1d, argMixer,
                    STFN.Core.Audio.SoundPlayers.iSoundPlayer.SoundDirections.PlaybackOnly, ReOpenStream: true, ReStartStream: true);
                SelectedTransducers.Mixer = argMixer;
            }
            else
            {
                Messager.MsgBox("Unable to start the sound player using the default settings!", Messager.MsgBoxStyle.Exclamation, "Sound player failure");
                return false;
            }
        }

        //if (StfBase.SoundPlayer.IsPlaying == true)
        //{

        // Starts listening to the FatalPlayerError event (first unsubsribing to avoid multiple subscriptions)
        Globals.StfBase.SoundPlayer.FatalPlayerError -= OnFatalPlayerError;
        Globals.StfBase.SoundPlayer.FatalPlayerError += OnFatalPlayerError;
        return true;
        //}
        //else
        //{
        //    Messager.MsgBox("Unable to start the player using the selected transducer!", Messager.MsgBoxStyle.Exclamation, "Sound player failure");
        //    return false;
        //}

    }

    private bool CreateTestGui()
    {

        if (CurrentSpeechTest != null)
        {

            try
            {

                // Getting the new speech test response view
                var newResponseView = speechTestProvider.GetSpeechTestResponseView(selectedSpeechTestName, CurrentSpeechTest, TestReponseGrid.Width, TestReponseGrid.Height);
                if (newResponseView != null)
                {
                    // Referencing the response view
                    CurrentResponseView = newResponseView;

                    // TODO: Select separate response window here, code not finished
                    bool openInSeparateWindow = false;
                    if (openInSeparateWindow)
                    {
                        // Adding to a separate window
                        ResponsePage responsePage = new ResponsePage(ref CurrentResponseView);
                        Window secondWindow = new Window(responsePage);
                        secondWindow.Title = "";
                        Application.Current.OpenWindow(secondWindow);
                    }
                    else
                    {
                        // Adding to the on-form test response grid
                        TestReponseGrid.Children.Clear();
                        TestReponseGrid.Children.Add(CurrentResponseView);
                    }

                    // Activating response handlers (removing first to avoid duplicates)
                    CurrentResponseView.ResponseGiven -= HandleResponseView_ResponseGiven;
                    CurrentResponseView.ResponseHistoryUpdated -= ResponseHistoryUpdate;
                    CurrentResponseView.CorrectionButtonClicked -= ResponseViewCorrectionButtonClicked;

                    CurrentResponseView.ResponseGiven += HandleResponseView_ResponseGiven;
                    CurrentResponseView.ResponseHistoryUpdated += ResponseHistoryUpdate;
                    CurrentResponseView.CorrectionButtonClicked += ResponseViewCorrectionButtonClicked;

                    return true;

                }
                throw new InvalidOperationException("No response view is available for this test.");
                               
            }
            catch (Exception ex)
            {
                ReportTrialError("Creating the response view", ex);
                return false;
            }
        }
        else
        {
            return false;
        }

    }



    async Task<bool> InitiateTesting()
    {

        if (TestIsInitiated == true)
        {
            // Exits right away if a test is already initiated. The user needs to pres the new-test button to be able to initiate a new test
            return true;
        }

        if (CurrentSpeechTest != null)
        {

            // Inactivating GUI updates of the TestOptions of the selected test. // N.B. As of now, this is never turned on again, which means that the GUI connection will not work properly after the test has been started. 
            // The reason we need to inactivate the GUI connection is that when the GUI is updated asynchronosly, some objects needed for testing may not have been set before they are needed.
            CurrentSpeechTest.SkipGuiUpdates = true;

            // Initializing the test
            Tuple<bool, string> testInitializationResponse = CurrentSpeechTest.InitializeCurrentTest();
            await HandleTestInitializationResult(testInitializationResponse);
            if (testInitializationResponse.Item1 == false)
            {

                // Initialization was not successful
                if (CurrentResponseView != null)
                {
                    // Removing event handlers
                    CurrentResponseView.ResponseGiven -= HandleResponseView_ResponseGiven;
                    CurrentResponseView.ResponseHistoryUpdated -= ResponseHistoryUpdate;
                    CurrentResponseView.CorrectionButtonClicked -= ResponseViewCorrectionButtonClicked;
                    CurrentResponseView.StartedByTestee -= StartedByTestee;

                    // Removing the response view
                    CurrentResponseView = null;

                }

                CurrentSpeechTest.TransducersChanged -= UpdateSoundPlayerSettings;
                CurrentSpeechTest = null;
                // HandleTestInitializationResult has already shown the specific reason.
                if (string.IsNullOrWhiteSpace(testInitializationResponse.Item2))
                    Messager.MsgBox("Check the required speech test settings.", Messager.MsgBoxStyle.Exclamation);
                return false;
            }

            // Unsubsribes from the sound player updates from the change of transducers
            CurrentSpeechTest.TransducersChanged -= UpdateSoundPlayerSettings;

            // Setting TestIsInitiated to true to allow starting the test, and block any re-initializations
            TestIsInitiated = true;
            return true;

        }
        else
        {
            switch (SharedSpeechTestObjects.GuiLanguage)
            {
                case STFN.Core.Utils.EnumCollection.Languages.Swedish:
                    Messager.MsgBox("Inget test kunde skapas!", Messager.MsgBoxStyle.Information, "Något gick fel!");
                    break;
                default:
                    Messager.MsgBox("No test has been created!", Messager.MsgBoxStyle.Information, "Something went wrong!");
                    break;
            }

            return false;
        }
    }

    async Task HandleTestInitializationResult(Tuple<bool, string> testInitializationResult)
    {
        if (testInitializationResult.Item2.Trim() != "")
        {
            string MsgBoxTitle = "";
            switch (SharedSpeechTestObjects.GuiLanguage)
            {
                case STFN.Core.Utils.EnumCollection.Languages.Swedish:
                    MsgBoxTitle = "Test valda testet säger:";
                    break;
                default:
                    MsgBoxTitle = "The selected test says:";
                    break;
            }
            await Messager.MsgBoxAsync(testInitializationResult.Item2.Trim(), Messager.MsgBoxStyle.Information, MsgBoxTitle);
        }
    }

    #endregion


    //The following methods should be common between all test types, and thus highly general: Basically, start test, loop over test trials, end test.
    #region Running_test 

    private int trialGeneration;
    private int pendingGeneration = -1;
    private bool startingTest;

    private async Task StartTestAsync()
    {
        if (startingTest || CurrentGuiLayoutState == GuiLayoutStates.TestIsRunning) return;

        startingTest = true;
        try
        {
            // This also runs when resuming an already initialized test.
            InactivateTalkback();
            TraceTrial("Starting test");
            if (!CreateTestGui()) return;
            if (!await InitiateTesting())
            {
                // Initialization failed. There are no trial results to finalize.
                TestReponseGrid.Children.Clear();
                TestOptionsGrid.Children.Clear();
                CurrentGuiLayoutState = GuiLayoutStates.InitialState;
                return;
            }

            CurrentGuiLayoutState = GuiLayoutStates.TestIsRunning;
            TraceTrial("Test initialized");
        }
        catch (Exception ex)
        {
            ReportTrialError("Initializing the test", ex);
            return;
        }
        finally
        {
            startingTest = false;
        }

        // A null input requests the first trial (or resumes a paused trial).
        await AdvanceTrialAsync(null, null);
    }

    private void PauseTest()
    {

        // Directing the call to the main thread if not already on the main thread
        /// if (MainThread.IsMainThread == false) { MethodBase currentMethod = MethodBase.GetCurrentMethod(); MainThread.BeginInvokeOnMainThread(() => { currentMethod.Invoke(this, null); }); return; }

        if (CurrentSpeechTest == null) { return; }

        // Just ignores this call if the current test does not support pausing
        if (CurrentSpeechTest.SupportsManualPausing == false) { return; }

        CurrentGuiLayoutState = GuiLayoutStates.TestIsPaused;

        Globals.StfBase.SoundPlayer.FadeOutPlayback();

        // Pause testing
        StopAllTrialEventTimers();

        // The test administrator must resume the test
        switch (SharedSpeechTestObjects.GuiLanguage)
        {
            case STFN.Core.Utils.EnumCollection.Languages.Swedish:
                StartTestBtn.Text = "Fortsätt";

                if (CurrentTestResultsView != null)
                {
                    CurrentTestResultsView.UpdateStartButtonText("Fortsätt");
                }

                break;
            default:
                StartTestBtn.Text = "Continue";

                if (CurrentTestResultsView != null)
                {
                    CurrentTestResultsView.UpdateStartButtonText("Continue");
                }

                break;
        }

        ShowResults();

        if (CurrentSpeechTest.PauseInformation == "")
        {
            switch (SharedSpeechTestObjects.GuiLanguage)
            {
                case STFN.Core.Utils.EnumCollection.Languages.Swedish:
                    CurrentSpeechTest.PauseInformation = "Testet är pausat";
                    break;
                default:
                    CurrentSpeechTest.PauseInformation = "The test has been paused";
                    break;
            }
        }

        // Registering timed trial event
        if (CurrentSpeechTest.CurrentTestTrial != null)
        {
            CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.PauseMessageShown, DateTime.Now));
        }

        // Reduplicating the message also in the caption to get at larger font size... (lazy idea, TOSO: improve in future versions)
        //await Messager.MsgBoxAsync(CurrentSpeechTest.PauseInformation, Messager.MsgBoxStyle.Information, CurrentSpeechTest.PauseInformation, "OK");

        CurrentResponseView.ShowMessage(CurrentSpeechTest.PauseInformation);

    }


    void StartedByTestee(object sender, EventArgs e)
    {
        // Not used
    }


    void ResponseViewCorrectionButtonClicked(object? sender, EventArgs? e)
    {
        // Registering timed trial event
        if (CurrentSpeechTest.CurrentTestTrial != null)
        {
            CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.TestAdministratorCorrectedResponse, DateTime.Now));
        }
    }


    void UpdateTestFormProgressbar(int Value, int Maximum, int Minimum)
    {

        // Directing the call to the main thread if not already on the main thread
        /// if (MainThread.IsMainThread == false) { MethodBase currentMethod = MethodBase.GetCurrentMethod(); MainThread.BeginInvokeOnMainThread(() => { currentMethod.Invoke(this, [Value, Maximum, Minimum]); }); return; }

        if (CurrentResponseView != null)
        {
            CurrentResponseView.UpdateTestFormProgressbar(Value, Maximum, Minimum);
        }

    }

    private async void HandleResponseView_ResponseGiven(object? sender, SpeechTestInputEventArgs? e)
    {
        // ResponseView raises this event on a worker. Timers belong to the UI thread.
        await MainThread.InvokeOnMainThreadAsync(() => AdvanceTrialAsync(sender, e));
    }

    private async Task AdvanceTrialAsync(object? sender, SpeechTestInputEventArgs? e)
    {
        int generation = trialGeneration;
        var test = CurrentSpeechTest;
        if (CurrentGuiLayoutState != GuiLayoutStates.TestIsRunning || test is null ||
            (sender != null && !ReferenceEquals(sender, CurrentResponseView)) ||
            pendingGeneration == generation) return;

        pendingGeneration = generation;
        string stage = "Waiting for response feedback";
        try
        {
            var receivedAt = e != null && e.LinguisticResponseTime != default ? e.LinguisticResponseTime : DateTime.Now;
            StopAllTrialEventTimers();
            // Retain the original feedback interval without sleeping a worker or
            // dispatching an unobserved MethodBase.Invoke callback.
            await Task.Delay(300);
            if (generation != trialGeneration || !ReferenceEquals(test, CurrentSpeechTest)) return;

            if (e != null && test.CurrentTestTrial != null)
            {
                var responseType = test.IsFreeRecall ? TestTrial.TimedTrialEvents.TestAdministratorPressedNextTrial
                    : TestTrial.TimedTrialEvents.ParticipantResponded;
                test.CurrentTestTrial.TimedEventsList.Add(Tuple.Create(responseType, receivedAt));
            }

            stage = e == null ? "Preparing the first or resumed trial" : "Processing the response";
            TraceTrial(stage);
            ProcessTrial(sender, e, ref stage);
        }
        catch (Exception ex)
        {
            ReportTrialError(stage, ex);
        }
        finally
        {
            if (pendingGeneration == generation) pendingGeneration = -1;
        }
    }

    private void ProcessTrial(object? sender, SpeechTestInputEventArgs? e, ref string stage)
    {
        var SpeechTestReply = CurrentSpeechTest.GetSpeechTestReply(sender, e);
        switch (SpeechTestReply)
        {

            case SpeechTest.SpeechTestReplies.ContinueTrial:

                // Doing nothing here, but instead waiting for more responses 

                break;

            case SpeechTest.SpeechTestReplies.GotoNextTrial:

                // Start/resume carries no new response to save.
                if (e != null)
                {
                    stage = "Saving trial results";
                    CurrentSpeechTest.SaveTestTrialResults();
                }

                stage = "Scheduling the trial";
                TraceTrial(stage);
                PresentTrial();

                break;

            case SpeechTest.SpeechTestReplies.PauseTestingWithCustomInformation:

                // No test results should be saved when going to pause, as the presented trial should be retaken
                // CurrentSpeechTest.SaveTestTrialResults();

                // Resets the test PauseInformation 
                PauseTest();
                CurrentSpeechTest.PauseInformation = "";

                break;

            case SpeechTest.SpeechTestReplies.TestIsCompleted:

                FinalizeTest(false);

                CurrentSpeechTest.SaveTestTrialResults();

                //if (CurrentSpeechTest != null)
                //{
                //    if (CurrentTestResultsView != null) {

                //        // Closing all extra windows (such as testresult windows) except this first one
                //        var windows = Application.Current.Windows.ToList();
                //        foreach (Window window in windows)
                //        {
                //            if (window != this.Window)
                //            {

                //            }
                //        }

                //        CurrentTestResultsView.TakeScreenShot(CurrentSpeechTest);

                //        Thread.Sleep(2000);

                //    }
                //}

                switch (SharedSpeechTestObjects.GuiLanguage)
                {
                    case STFN.Core.Utils.EnumCollection.Languages.Swedish:
                        Messager.MsgBox(CurrentSpeechTest.GetTestCompletedGuiMessage(), Messager.MsgBoxStyle.Information, "Klart!", "OK");
                        break;
                    default:
                        Messager.MsgBox(CurrentSpeechTest.GetTestCompletedGuiMessage(), Messager.MsgBoxStyle.Information, "Finished", "OK");
                        break;
                }

                break;

            case SpeechTest.SpeechTestReplies.AbortTest:


                FinalizeTest(true);

                CurrentSpeechTest.SaveTestTrialResults();

                //if (CurrentSpeechTest != null)
                //{
                //    if (CurrentTestResultsView != null) { CurrentTestResultsView.TakeScreenShot(CurrentSpeechTest); }
                //}

                //CurrentTestResultsView.Focus();

                //Thread.Sleep(2000);

                AbortTest(false);

                break;

            default:
                break;

        }

        stage = "Updating trial progress";
        // Updating progress (if test is not completed)
        if (SpeechTestReply != SpeechTest.SpeechTestReplies.TestIsCompleted)
        {
            STFN.Core.ProgressInfo CurrentProgress = CurrentSpeechTest.GetProgress();
            if (CurrentProgress != null)
            {
                UpdateTestFormProgressbar(CurrentProgress.Value, CurrentProgress.Maximum, CurrentProgress.Minimum);
            }
        }

        stage = "Displaying trial results";
        // Showing results if results view is visible
        if (currentLayoutConfiguration == LayoutConfiguration.Settings_Result |
            currentLayoutConfiguration == LayoutConfiguration.Settings_Result_Response |
            HasExternalResultsView == true)
        {
            ShowResults();
        }

    }

    void ResponseHistoryUpdate(object? sender, SpeechTestInputEventArgs? e)
    {

        // Acctually this should probably be dealt with on a worker thread, so leaves it on the incoming thread
        // Directing the call to the main thread if not already on the main thread
        // if (MainThread.IsMainThread == false) { MethodBase currentMethod = MethodBase.GetCurrentMethod(); MainThread.BeginInvokeOnMainThread(() => { currentMethod.Invoke(this, [sender, e]); }); return; }

        // Registering timed trial event
        if (CurrentSpeechTest.CurrentTestTrial != null)
        {
            CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.TestAdministratorCorrectedHistoricResponse, DateTime.Now));
        }

        CurrentSpeechTest.UpdateHistoricTrialResults(sender, e);
    }

    void PresentTrial()
    {

        // Directing the call to the main thread if not already on the main thread
        /// if (MainThread.IsMainThread == false) { MethodBase currentMethod = MethodBase.GetCurrentMethod(); MainThread.BeginInvokeOnMainThread(() => { currentMethod.Invoke(this, null); }); return; }


        // Initializing a new trial, this should always stop any timers in the CurrentResponseView that may still be running from the previuos trial 
        CurrentResponseView.InitializeNewTrial();

        // Here we could add a method that starts preparing the output sound, to save some processing time
        // StfBase.SoundPlayer.PrepareNewOutputSounds(ref CurrentSpeechTest.CurrentTestTrial.Sound);

        testTrialEventTimerList = new List<IDispatcherTimer>();

        if (CurrentSpeechTest.CurrentTestTrial?.TrialEventList == null)
            throw new InvalidOperationException("The test did not supply a trial event list.");

        foreach (var trialEvent in CurrentSpeechTest.CurrentTestTrial.TrialEventList)
        {

            //IDispatcherProvider trialProvider = null;

            // Create and setup timer
            IDispatcherTimer trialEventTimer;
            trialEventTimer = Application.Current.Dispatcher.CreateTimer();
            trialEventTimer.Interval = TimeSpan.FromMilliseconds(trialEvent.TickTime);
            trialEventTimer.Tick += TrialEventTimer_Tick;
            trialEventTimer.IsRepeating = false;
            testTrialEventTimerList.Add(trialEventTimer);

            // Storing the timer here to be able to comparit later. Bad idea I know! But find no better now...
            trialEvent.Box = trialEventTimer;
        }

        // Registering timed trial event
        if (CurrentSpeechTest.CurrentTestTrial != null)
        {
            CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.TrialStarted, DateTime.Now));
        }


        // Starting the trial
        foreach (IDispatcherTimer timer in testTrialEventTimerList)
        {
            timer.Start();
        }

    }

    void TrialEventTimer_Tick(object? sender, EventArgs e)
    {
        if (CurrentGuiLayoutState != GuiLayoutStates.TestIsRunning ||
            sender is not IDispatcherTimer CurrentTimer || !testTrialEventTimerList.Contains(CurrentTimer)) return;

        string stage = "Presenting a trial event";
        try
        {
            CurrentTimer.Stop();

            // Hiding everything if there was no test, no trial or no TrialEventList
            if (CurrentSpeechTest == null)
            {
                CurrentResponseView.HideAllItems();
                return;
            }
            if (CurrentSpeechTest.CurrentTestTrial == null)
            {
                CurrentResponseView.HideAllItems();
                return;
            }
            if (CurrentSpeechTest.CurrentTestTrial.TrialEventList == null)
            {
                CurrentResponseView.HideAllItems();
                return;
            }

            // Triggering the next trial event
            foreach (var trialEvent in CurrentSpeechTest.CurrentTestTrial.TrialEventList)
            {
                if (CurrentTimer == trialEvent.Box)
                {

                    // Issuing the current trial event

                    switch (trialEvent.Type)
                    {
                        case ResponseViewEvent.ResponseViewEventTypes.PlaySound:

                            if (CurrentSpeechTest.CurrentTestTrial != null)
                            {
                                // Registering timed trial events
                                CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.SoundStartedPlay, DateTime.Now));

                                // Actually deriving the times for the linguistic portion of the sound
                                CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.LinguisticSoundStarted,
                                    DateTime.Now.AddSeconds(CurrentSpeechTest.CurrentTestTrial.LinguisticSoundStimulusStartTime)));

                                CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.LinguisticSoundEnded,
                                    DateTime.Now.AddSeconds(CurrentSpeechTest.CurrentTestTrial.LinguisticSoundStimulusStartTime + CurrentSpeechTest.CurrentTestTrial.LinguisticSoundStimulusDuration)));
                            }

                            if (CurrentSpeechTest.CurrentTestTrial.Sound == null)
                                throw new InvalidDataException("The test did not produce an audio stimulus.");
                            stage = "Submitting trial audio";
                            TraceTrial(stage);
                            if (!Globals.StfBase.SoundPlayer.SwapOutputSounds(ref CurrentSpeechTest.CurrentTestTrial.Sound))
                                throw new InvalidOperationException("The audio player did not accept the trial.");

                            break;

                        case ResponseViewEvent.ResponseViewEventTypes.StopSound:

                            // Registering timed trial event
                            if (CurrentSpeechTest.CurrentTestTrial != null)
                            {
                                CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.SoundStopped, DateTime.Now));
                            }

                            Globals.StfBase.SoundPlayer.FadeOutPlayback();
                            break;

                        case ResponseViewEvent.ResponseViewEventTypes.ShowVisualSoundSources:

                            // Registering timed trial event
                            if (CurrentSpeechTest.CurrentTestTrial != null)
                            {
                                CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.VisualSoundSourcesShown, DateTime.Now));
                            }

                            List<ResponseView.VisualizedSoundSource> soundSources = new List<ResponseView.VisualizedSoundSource>();
                            soundSources.Add(new ResponseView.VisualizedSoundSource { X = 0.3, Y = 0.15, Width = 0.1, Height = 0.1, Rotation = -15, Text = "S1", SourceLocationsName = "Left" });
                            soundSources.Add(new ResponseView.VisualizedSoundSource { X = 0.7, Y = 0.15, Width = 0.1, Height = 0.1, Rotation = 15, Text = "S2", SourceLocationsName = "Right" });
                            CurrentResponseView.AddSourceAlternatives(soundSources.ToArray());
                            break;

                        case ResponseViewEvent.ResponseViewEventTypes.ShowResponseAlternativePositions:

                            // Registering timed trial event
                            if (CurrentSpeechTest.CurrentTestTrial != null)
                            {
                                CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.ResponseAlternativePositionsShown, DateTime.Now));
                            }

                            CurrentResponseView.ShowResponseAlternativePositions(CurrentSpeechTest.CurrentTestTrial.ResponseAlternativeSpellings);
                            break;

                        case ResponseViewEvent.ResponseViewEventTypes.ShowResponseAlternatives:

                            // Registering timed trial event
                            if (CurrentSpeechTest.CurrentTestTrial != null)
                            {
                                CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.ResponseAlternativesShown, DateTime.Now));
                            }

                            CurrentResponseView.ShowResponseAlternatives(CurrentSpeechTest.CurrentTestTrial.ResponseAlternativeSpellings);
                            break;

                        case ResponseViewEvent.ResponseViewEventTypes.ShowVisualCue:

                            // Registering timed trial event
                            if (CurrentSpeechTest.CurrentTestTrial != null)
                            {
                                CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.VisualQueShown, DateTime.Now));
                            }

                            CurrentResponseView.ShowVisualCue();
                            break;

                        case ResponseViewEvent.ResponseViewEventTypes.HideVisualCue:

                            // Registering timed trial event
                            if (CurrentSpeechTest.CurrentTestTrial != null)
                            {
                                CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.VisualQueHidden, DateTime.Now));
                            }

                            CurrentResponseView.HideVisualCue();
                            break;

                        case ResponseViewEvent.ResponseViewEventTypes.ShowResponseTimesOut:

                            // Registering timed trial event
                            if (CurrentSpeechTest.CurrentTestTrial != null)
                            {
                                CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.ResponseTimeWasOut, DateTime.Now));
                            }

                            CurrentResponseView.ResponseTimesOut();
                            break;

                        case ResponseViewEvent.ResponseViewEventTypes.ShowMessage:

                            // Registering timed trial event
                            if (CurrentSpeechTest.CurrentTestTrial != null)
                            {
                                CurrentSpeechTest.CurrentTestTrial.TimedEventsList.Add(new Tuple<TestTrial.TimedTrialEvents, DateTime>(TestTrial.TimedTrialEvents.MessageShown, DateTime.Now));
                            }

                            string tempMessage = "This is a temporary message";
                            CurrentResponseView.ShowMessage(tempMessage);
                            break;

                        case ResponseViewEvent.ResponseViewEventTypes.HideAll:

                            CurrentResponseView.HideAllItems();
                            break;

                        default:
                            break;
                    }

                    break;
                }
            }
        }
        catch (Exception ex)
        {
            ReportTrialError(stage, ex);
        }
    }

    void StopAllTrialEventTimers()
    {
        if (testTrialEventTimerList == null) return;
        foreach (var timer in testTrialEventTimerList)
        {
            timer.Tick -= TrialEventTimer_Tick;
            timer.Stop();
        }
        testTrialEventTimerList.Clear();
    }

    void FinalizeTest(bool wasStoppedBeforeFinished)
    {

        // Directing the call to the main thread if not already on the main thread
        /// if (MainThread.IsMainThread == false) { MethodBase currentMethod = MethodBase.GetCurrentMethod(); MainThread.BeginInvokeOnMainThread(() => { currentMethod.Invoke(this, new object[] { wasStoppedBeforeFinished }); }); return; }

        // Stopping all timers
        StopAllTrialEventTimers();
        if (CurrentResponseView != null)
        {
            CurrentResponseView.HideAllItems();
        }

        // Fading out sound
        if (Globals.StfBase.SoundPlayer != null)
        {
            if (Globals.StfBase.SoundPlayer.IsPlaying == true)
            {
                Globals.StfBase.SoundPlayer.FadeOutPlayback();
            }
        }

        //// Showing panels again
        //if (HasExternalResultsView)
        //{
        //    SetLayoutConfiguration(LayoutConfiguration.Settings);
        //}
        //else
        //{
        //    SetLayoutConfiguration(LayoutConfiguration.Settings_Result);
        //}

        // Restting start button text
        switch (SharedSpeechTestObjects.GuiLanguage)
        {
            case STFN.Core.Utils.EnumCollection.Languages.Swedish:
                StartTestBtn.Text = "Start";
                break;
            default:
                StartTestBtn.Text = "Start";
                break;
        }

        CurrentGuiLayoutState = GuiLayoutStates.TestIsStopped;

        if (CurrentSpeechTest != null)
        {
            // Attempting to finalize the test protocol, if aborted ahead of time
            if (wasStoppedBeforeFinished == true)
            {
                CurrentSpeechTest.FinalizeTestAheadOfTime();
            }

            // Getting test results

            // Displaying test results
            ShowResults();

            // Saving test results to file
            // CurrentSpeechTest.SaveTableFormatedTestResults();

        }

    }




    async void AbortTest(bool closeApp)
    {

        // Directing the call to the main thread if not already on the main thread
        /// if (MainThread.IsMainThread == false) { MethodBase currentMethod = MethodBase.GetCurrentMethod(); MainThread.BeginInvokeOnMainThread(() => { currentMethod.Invoke(this, new object[] { closeApp }); }); return; }

        bool showDefaultInfo = true;
        bool msgBoxResult;

        if (CurrentSpeechTest != null)
        {
            if (CurrentSpeechTest.AbortInformation != "")
            {
                showDefaultInfo = false;
                msgBoxResult = await Messager.MsgBoxAsync(CurrentSpeechTest.AbortInformation, Messager.MsgBoxStyle.Information, CurrentSpeechTest.AbortInformation, "OK");
            }
        }
        if (showDefaultInfo == true)
        {
            switch (SharedSpeechTestObjects.GuiLanguage)
            {
                case STFN.Core.Utils.EnumCollection.Languages.Swedish:
                    msgBoxResult = await Messager.MsgBoxAsync("Testet har avbrutits.", Messager.MsgBoxStyle.Information, "Avslutat", "OK");
                    break;
                default:
                    msgBoxResult = await Messager.MsgBoxAsync("The test had to be aborted.", Messager.MsgBoxStyle.Information, "Aborted", "OK");
                    break;
            }
        }
        if (closeApp == true)
        {
            Messager.RequestCloseApp();
        }
    }

    void ShowResults()
    {

        if (CurrentSpeechTest != null)
        {
            switch (CurrentSpeechTest.GuiResultType)
            {
                case SpeechTest.GuiResultTypes.StringResults:

                    CurrentTestResultsView.ShowTestResults(CurrentSpeechTest.GetResultStringForGui());

                    break;
                case SpeechTest.GuiResultTypes.VisualResults:

                    CurrentTestResultsView.ShowTestResults(CurrentSpeechTest);

                    break;
                default:
                    break;
            }
        }
    }

    #endregion

    #region Unexpected_errors

    private static void TraceTrial(string message)
    {
#if ANDROID
        Android.Util.Log.Info("STF.Trial", message);
#else
        System.Diagnostics.Debug.WriteLine(message);
#endif
    }

    private static void LogTrialFailure(string stage, Exception failure)
    {
        // Keep file paths, participant IDs and responses out of the system log.
        // Show the detailed error locally. Preserve each inner stack in logcat.
        for (Exception? error = failure; error != null; error = error.InnerException)
        {
            TraceTrial($"{stage} failed ({error.GetType().FullName})");
            foreach (var line in (error.StackTrace ?? "").Split('\n'))
            {
                int source = line.IndexOf(" in ", StringComparison.Ordinal);
                if (line.Length != 0) TraceTrial(source < 0 ? line : line[..source]);
            }
        }
    }

    private void ReportTrialError(string stage, Exception failure)
    {
        LogTrialFailure(stage, failure);
        // Do not finalize, score or export a trial that failed to start.
        void CleanUp(Action action)
        {
            try { action(); }
            catch (Exception ex) { LogTrialFailure("Stopping the failed trial", ex); }
        }
        CleanUp(StopAllTrialEventTimers);
        CleanUp(() => CurrentResponseView?.StopAllTimers());
        CleanUp(() =>
        {
            if (Globals.StfBase.SoundPlayer?.IsPlaying == true)
                Globals.StfBase.SoundPlayer.FadeOutPlayback();
        });
        if (CurrentSpeechTest != null)
            CurrentSpeechTest.TransducersChanged -= UpdateSoundPlayerSettings;
        TestIsInitiated = false;
        CurrentSpeechTest = null;
        CleanUp(CloseExtraWindows);
        CurrentTestResultsView = null;
        CurrentResponseView = null;
        CleanUp(() => TestReponseGrid.Children.Clear());
        CleanUp(() => TestResultGrid.Children.Clear());
        CleanUp(() => TestOptionsGrid.Children.Clear());
        CurrentTestOptionsView = null;
        CurrentGuiLayoutState = GuiLayoutStates.TestSelection;
        SpeechTestPicker.SelectedIndex = -1;
        SpeechMaterialPicker.SelectedIndex = -1;
        var cause = failure.GetBaseException();
        Messager.MsgBox($"{stage} failed ({cause.GetType().Name}).\n\n{cause.Message}",
            Messager.MsgBoxStyle.Exclamation, "Speech test stopped");
    }

    private void OnFatalPlayerError()
    {
        var test = CurrentSpeechTest;
        Dispatcher.Dispatch(() =>
        {
            if (test == null || !ReferenceEquals(test, CurrentSpeechTest)) return;
            OnFatalPlayerErrorSafe();
        });
    }

    private void OnFatalPlayerErrorSafe()
    {
        InactivateTalkback();

        switch (SharedSpeechTestObjects.GuiLanguage)
        {
            case STFN.Core.Utils.EnumCollection.Languages.Swedish:
                CurrentSpeechTest.AbortInformation = "Ett fel har uppstått med ljuduppspelningen! \n\nHar ljudgivarna kopplats ur?\n\nTestet måste avbrytas och appen stängas!\n\nKlicka OK, se till att rätt ljudgivare är inkopplade och starta sedan om appen.";
                break;
            default:
                CurrentSpeechTest.AbortInformation = "An error occured with the sound playback! \n\nHas the sound device been disconnected?\n\nThe test must be aborted and the app closed.\n\nPlease Click OK, ensure that the sound device is connected and then restart the app!";
                break;
        }

        FinalizeTest(true);

        CurrentSpeechTest.SaveTestTrialResults();

        AbortTest(true);

    }

    #endregion

    #region Talk_forward

    private void TalkbackVolumeSlider_ValueChanged(object sender, ValueChangedEventArgs e)
    {
        TalkbackGain = (float)e.NewValue;
    }

    private float talkbackGain;
    private bool talkForwardHeadphones;

    private void UpdateTalkForwardGainLabel()
    {
#if ANDROID
        if (talkForwardHeadphones)
        {
            float requested = TalkForwardPcm.HeadphoneGainDb(talkbackGain);
            TalkbackGainlevel_Span.Text = $"{talkbackGain:0} \u2192 {requested:+0;-0;0} dB";
            return;
        }
#endif
        TalkbackGainlevel_Span.Text = $"{talkbackGain:0} dB";
    }

    public float TalkbackGain
    {
        get { return talkbackGain; }
        set
        {
            talkbackGain = (float)Math.Round((double)value);
            UpdateTalkForwardGainLabel();
            Globals.StfBase.SoundPlayer.TalkbackGain = talkbackGain;
        }
    }

    private STFN.Core.Audio.SoundPlayers.iSoundPlayer? talkForwardPlayer;
    private Window? talkForwardWindow;
    private Page? talkForwardPage;

    private void TapGestureRecognizer_Tapped(object sender, TappedEventArgs e)
    {
        if (talkForwardPlayer != null) InactivateTalkback();
        else if (!startingTest && CurrentGuiLayoutState != GuiLayoutStates.TestIsRunning) ActivateTalkForward();
    }

    private void LeaveTalkForward(object? sender, EventArgs e) => InactivateTalkback();

    private void InactivateTalkback()
    {
        var player = talkForwardPlayer;
        if (player == null) return;
        talkForwardPlayer = null;
        talkForwardHeadphones = false;
        UpdateTalkForwardGainLabel();
        Unloaded -= LeaveTalkForward;
        if (talkForwardWindow != null)
        {
            talkForwardWindow.Stopped -= LeaveTalkForward;
            talkForwardWindow.Destroying -= LeaveTalkForward;
            talkForwardWindow = null;
        }
        if (talkForwardPage != null)
        {
            talkForwardPage.Disappearing -= LeaveTalkForward;
            talkForwardPage = null;
        }
        TalkbackButton.BackgroundColor = Colors.Gray;
        TalkbackButton.BorderColor = Colors.LightGrey;
        player.StopTalkback();
    }

    private void ActivateTalkForward()
    {
        if (!Globals.StfBase.SoundPlayerIsInitialized()) return;
        var player = Globals.StfBase.SoundPlayer;
        if (!player.SupportsTalkBack) return;
        try
        {
            if (!player.IsPlaying && !UpdateSoundPlayerSettings()) return;
            talkForwardPlayer = player;
            Unloaded += LeaveTalkForward;
            talkForwardWindow = Window;
            if (talkForwardWindow != null)
            {
                talkForwardWindow.Stopped += LeaveTalkForward;
                talkForwardWindow.Destroying += LeaveTalkForward;
            }
            for (Element? parent = Parent; parent != null; parent = parent.Parent)
                if (parent is Page page)
                {
                    talkForwardPage = page;
                    page.Disappearing += LeaveTalkForward;
                    break;
                }

            TalkbackButton.BackgroundColor = Colors.Gold;
            player.TalkbackGain = talkbackGain;
#if ANDROID
            if (player is AndroidAudioTrackPlayer android)
            {
                android.StartTalkForward(TalkForwardStatus);
                return;
            }
            if (player is AndroidUsbAudioPlayer usb)
            {
                usb.StartTalkForward(TalkForwardStatus);
                return;
            }
#endif
            player.StartTalkback();
            TalkForwardStatus(null);
        }
        catch (Exception ex)
        {
            TalkForwardStatus(ex.GetBaseException().Message);
        }
    }

    private void TalkForwardStatus(string? error, bool headphones = false)
    {
        if (error != null)
        {
            InactivateTalkback();
            Messager.MsgBox(error, Messager.MsgBoxStyle.Exclamation, "Talk-forward");
            return;
        }
        if (talkForwardPlayer == null) return;
        talkForwardHeadphones = headphones;
        UpdateTalkForwardGainLabel();
        TalkbackButton.BackgroundColor = Colors.GreenYellow;
        TalkbackButton.BorderColor = Colors.YellowGreen;
    }

    #endregion


    #region Audiograms_related_stuff_not_yet_implemented

    // This region should contain audiogram related stuff, not yet implemented

    void IDrawable.Draw(ICanvas canvas, RectF dirtyRect)
    {

        //MyAudiogramView.Audiogram.Draw(canvas, dirtyRect);

    }

    #endregion

}



