using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;

namespace E2e4.Office.Reflow.Desktop;

/// <summary>Asks for the app registration to sign in with: shown on the first file, and from the Settings button.</summary>
internal sealed partial class SettingsDialog : ContentDialog
{
    private readonly TextBox _clientId;
    private readonly TextBox _tenantId;

    public SettingsDialog(XamlRoot root, AppSettings? current)
    {
        XamlRoot = root;
        Title = "Sign-in settings";
        PrimaryButtonText = "Save";
        CloseButtonText = "Cancel";
        DefaultButton = ContentDialogButton.Primary;

        _clientId = new TextBox { Header = "Application (client) ID", Text = current?.ClientId ?? string.Empty, PlaceholderText = "00000000-0000-0000-0000-000000000000" };
        _tenantId = new TextBox { Header = "Directory (tenant) ID or domain", Text = current?.TenantId ?? string.Empty, PlaceholderText = "Optional: your organisation's tenant" };
        _clientId.TextChanged += (_, _) => IsPrimaryButtonEnabled = _clientId.Text.Trim().Length > 0;
        IsPrimaryButtonEnabled = _clientId.Text.Trim().Length > 0;

        Content = new StackPanel
        {
            Spacing = 12,
            Width = 420,
            Children =
            {
                new TextBlock
                {
                    TextWrapping = TextWrapping.Wrap,
                    Text = "Reflow signs you in to Microsoft 365 with an Entra app registration: a public client with the http://localhost "
                        + "redirect URI and the delegated Files.ReadWrite permission. Your documents pass briefly through your own OneDrive.",
                },
                _clientId,
                _tenantId,
            },
        };
    }

    /// <summary>The settings entered, once the dialog was saved.</summary>
    public AppSettings? Result { get; private set; }

    /// <summary>Shows the dialog; returns the new settings, saved to disk, or null if it was cancelled.</summary>
    public async Task<AppSettings?> AskAsync()
    {
        if (await ShowAsync() != ContentDialogResult.Primary)
        {
            return null;
        }
        Result = new AppSettings(_clientId.Text.Trim(), AppSettings.Blank(_tenantId.Text));
        Result.Save();
        return Result;
    }
}
