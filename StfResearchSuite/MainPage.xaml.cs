// License
// This project Is available free for noncommercial use under the PolyForm Noncommercial License 1.0.0.
// Commercial use requires a separate commercial license.See the `LICENSE` file for details.
// 
// Copyright (c) 2025 Erik Witte


using CommunityToolkit.Maui.Core.Primitives;
using CommunityToolkit.Maui.Views;
using Microsoft.Maui.Controls.Internals;
using Microsoft.Maui.Layouts;
using STFN;
using STFN.Core;
using STFM.Extension;
using System.ComponentModel;
using System.Diagnostics;
using System.Reflection;

namespace OstfTabletSuite
{
    public partial class MainPage : ContentPage, IStfGui
    {
        //public static STFM.SoundPlayer MainPageSoundPlayer = null;
        //public static MediaElement MainPageMediaElement = null;

        public MainPage()
        {
            InitializeComponent();

            // Instantiating the StfBase object
            Globals.StfBase = new STFN.Extension.SftBaseExtension();

            Messager.OnNewMessage += (title, message, cancelButtonText) =>
            {
                // Fire and forget the async call
                _ = DisplayMessage(title, message, cancelButtonText);
            };

            // If this should cause problems, a try- ctach block could be added to the lambda (and those below), like this
            //STFN.Messager.OnNewMessage += (title, message, cancelButtonText) =>
            //{
            //    _ = Task.Run(async () =>
            //    {
            //        try
            //        {
            //            await DisplayMessage(title, message, cancelButtonText);
            //        }
            //        catch (Exception ex)
            //        {
            //            // Log or handle exceptions here
            //            Console.WriteLine($"Error: {ex.Message}");
            //        }
            //    });
            //};


            Messager.OnNewAsyncMessage += (sender, e) =>
            {
                // Fire and forget the async call
                _ = DisplayMessageAsync(sender!, e);
            };

            Messager.OnNewQuestion += (sender, e) =>
            {
                // Fire and forget the async call
                _ = DisplayBooleanQuestion(sender!, e);
            };

            //STFN.Messager.OnNewMessage += DisplayMessage;
            //STFN.Messager.OnNewAsyncMessage += DisplayMessageAsync;
            //STFN.Messager.OnNewQuestion += DisplayBooleanQuestion;

            Messager.OnGetSaveFilePath += GetSaveFilePath;
            Messager.OnGetFolder += GetFolder;
            Messager.OnGetOpenFilePath += GetOpenFilePath;
            Messager.OnGetOpenFilePaths += GetOpenFilePaths;
            Messager.OnCloseAppRequest += CloseApp;

            // Testing otoscopy view
            //Content = new STFM.Extension.Views.OtoscopyView();


        }

        public void WelcomePageAllDone(object sender, EventArgs e)
        {

            this.Content = null;

            if (MyWelcomeView.RunScreeningTest)
            {
                var screening = new STFM.Extension.Views.FullScreeningView
                {
                    VerticalOptions = LayoutOptions.Fill,
                    HorizontalOptions = LayoutOptions.Fill
                };
                screening.Closed += ScreeningClosed;
                Content = screening;

                void ScreeningClosed(object? source, EventArgs args)
                {
                    screening.Closed -= ScreeningClosed;
                    if (ReferenceEquals(Content, screening))
                        Content = MyWelcomeView;
                }
            }
            else
            {
                //Setting up the STFM.Extension speechTestProvider 
                STFM.SpeechTestProvider speechTestProvider = new STFM.Extension.SpeechTestProvider();

                var mySpeechTest = new STFM.Views.SpeechTestView(speechTestProvider)
                {
                    VerticalOptions = LayoutOptions.Fill,
                    HorizontalOptions = LayoutOptions.Fill
                };
                mySpeechTest.InitializationFailed += AudioViewInitializationFailed;
                Content = mySpeechTest;
            }

        }

        protected override bool OnBackButtonPressed()
        {
            var screening = Content as STFM.Extension.Views.FullScreeningView
                ?? MyWelcomeView.ActiveScreening;
            if (screening is not null)
            {
                _ = screening.CloseAsync();
                return true;
            }
            return base.OnBackButtonPressed();
        }

        public void WelcomePageStartCalibrator(object sender, EventArgs e)
        {

            this.Content = null;

            var mySpeechTest = new STFM.Views.SpeechTestCalibrationView
            {
                VerticalOptions = LayoutOptions.Fill,
                HorizontalOptions = LayoutOptions.Fill
            };

            mySpeechTest.InitializationFailed += AudioViewInitializationFailed;
            Content = mySpeechTest;

        }

        private void AudioViewInitializationFailed(object? sender, EventArgs e)
        {
            if (sender is STFM.Views.SpeechTestView speech)
                speech.InitializationFailed -= AudioViewInitializationFailed;
            else if (sender is STFM.Views.SpeechTestCalibrationView calibration)
                calibration.InitializationFailed -= AudioViewInitializationFailed;

            // A delayed failure must not replace a newer screen.
            if (ReferenceEquals(Content, sender))
                Content = MyWelcomeView;
        }

        public async Task DisplayMessage(string title, string message, string cancelButtonText)
        {
            // Directing the call to the main thread if not already on the main thread
            if (MainThread.IsMainThread == false)
            {
                await MainThread.InvokeOnMainThreadAsync(async () =>
                {
                    await DisplayMessage(title, message, cancelButtonText); // Directly call the method
                });
            }
            else
            {
                await DisplayAlertAsync(title, message, cancelButtonText);
            }
        }

        //public async void DisplayMessage(string title, string message, string cancelButtonText)
        //{
        //    // Directing the call to the main thread if not already on the main thread
        //    if (MainThread.IsMainThread == false) { MethodBase currentMethod = MethodBase.GetCurrentMethod(); MainThread.BeginInvokeOnMainThread(() => { currentMethod.Invoke(this, new object[] { title, message, cancelButtonText }); }); return; }

        //    await DisplayAlert(title, message, cancelButtonText);
        //}


        public static void CloseApp()
        {
            Application.Current?.Quit();
        }

        public async Task DisplayMessageAsync(object sender, MessageEventArgs e)
        {

            // Directing the call to the main thread if not already on the main thread
            if (MainThread.IsMainThread == false)
            {
                await MainThread.InvokeOnMainThreadAsync(async () =>
                {
                    await DisplayMessageAsync(sender, e); // Directly call the method
                });
            }
            else
            {
                 await DisplayAlertAsync(e.Title, e.Message, e.CancelButtonText);
                // Setting false as response
                e.TaskCompletionSource.SetResult(false);
            }
        }

        //public async void DisplayMessageAsync(object sender, MessageEventArgs e)
        //{
        //    // Directing the call to the main thread if not already on the main thread
        //    if (MainThread.IsMainThread == false) { MethodBase currentMethod = MethodBase.GetCurrentMethod(); MainThread.BeginInvokeOnMainThread(() => { currentMethod.Invoke(this, new object[] { sender, e }); }); return; }

        //    await DisplayAlert(e.Title, e.Message, e.CancelButtonText);
        //    // Setting false as response
        //    e.TaskCompletionSource.SetResult(false);
        //}


        public async Task DisplayBooleanQuestion(object sender, QuestionEventArgs e)
        {

            // Directing the call to the main thread if not already on the main thread
            if (MainThread.IsMainThread == false)
            {
                await MainThread.InvokeOnMainThreadAsync(async () =>
                {
                    await DisplayBooleanQuestion(sender, e); // Directly call the method
                });
                return;
            }
            else {

                //See more at https://learn.microsoft.com/en-us/dotnet/maui/user-interface/pop-ups?view=net-maui-8.0

                bool answer = await DisplayAlertAsync(e.Title, e.Question, e.AcceptButtonText, e.CancelButtonText);

                e.TaskCompletionSource.SetResult(answer);
            }
        }


        //public async void DisplayBooleanQuestion(object sender, QuestionEventArgs e)
        //{

        //    // Directing the call to the main thread if not already on the main thread
        //    if (MainThread.IsMainThread == false) { MethodBase currentMethod = MethodBase.GetCurrentMethod(); MainThread.BeginInvokeOnMainThread(() => { currentMethod.Invoke(this, new object[] { sender, e }); }); return; }

        //    //See more at https://learn.microsoft.com/en-us/dotnet/maui/user-interface/pop-ups?view=net-maui-8.0

        //    bool answer = await DisplayAlert(e.Title, e.Question, e.AcceptButtonText, e.CancelButtonText);

        //    e.TaskCompletionSource.SetResult(answer);

        //}

        public void GetSaveFilePath(object? sender, PathEventArgs e)
        {

            //throw new NotImplementedException();
        }

        public void GetFolder(object? sender, PathEventArgs e)
        {

           //throw new NotImplementedException();
        }

        public void GetOpenFilePath(object? sender, PathEventArgs e)
        {

            //throw new NotImplementedException();
        }

        public void GetOpenFilePaths(object? sender, PathsEventArgs e)
        {

            //throw new NotImplementedException();
        }
    }
}

