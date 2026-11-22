using Microsoft.UI.Xaml;

namespace E2e4.Office.Reflow.Desktop;

/// <summary>The application: opens the one window.</summary>
public partial class App : Application
{
    private MainWindow? _window;

    public App()
    {
        InitializeComponent();
    }

    protected override void OnLaunched(LaunchActivatedEventArgs args)
    {
        _window = new MainWindow();
        _window.Activate();

        //Files given on the command line (dropped on Reflow.exe or a shortcut to it, or sent with "Send to") are worked on at once.
        _window.OpenWhenLoaded(Environment.GetCommandLineArgs()[1..]);
    }
}
