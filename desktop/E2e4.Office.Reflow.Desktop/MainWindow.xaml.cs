using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;

using Azure.Core;
using Azure.Identity;

using E2e4.Office.Reflow.Desktop.Auth;

using Microsoft.UI.Windowing;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Media;
using Microsoft.Windows.Storage.Pickers;

using Windows.ApplicationModel.DataTransfer;
using Windows.Graphics;
using Windows.Storage;

namespace E2e4.Office.Reflow.Desktop;

/// <summary>
/// The one window: files dropped on the upload area (or chosen) are worked on one at a time, in-process through Microsoft Graph with the
/// user's own sign-in, and each finished file appears in the results list, from which it can be dragged out, saved or opened.
/// </summary>
public sealed partial class MainWindow : Window
{
    private static readonly HttpClient Http = new();

    private readonly Queue<(string Path, ResultItem Item, bool AlsoPdf)> _pending = new();
    private AppSettings? _settings;
    private SignIn? _signIn;
    private bool _processing;
    private bool _dialogOpen;

    public MainWindow()
    {
        InitializeComponent();
        Items.CollectionChanged += (_, _) => EmptyText.Visibility = Items.Count == 0 ? Visibility.Visible : Visibility.Collapsed;

        AppWindow.SetIcon(Path.Combine(AppContext.BaseDirectory, "Assets", "Reflow.ico"));
        double scale = GetDpiForWindow(WinRT.Interop.WindowNative.GetWindowHandle(this)) / 96.0;
        AppWindow.Resize(new SizeInt32((int)(640 * scale), (int)(760 * scale)));
        if (AppWindow.Presenter is OverlappedPresenter presenter)
        {
            presenter.PreferredMinimumWidth = (int)(480 * scale);
            presenter.PreferredMinimumHeight = (int)(560 * scale);
        }

        //The list starts empty each time, so results from an earlier run are no longer reachable.
        ResultStore.DeleteAll();
        _settings = AppSettings.Load();
        if (_settings != null)
        {
            _signIn = new SignIn(_settings);
            _ = ShowAccountAsync();
        }
    }

    public ObservableCollection<ResultItem> Items { get; } = [];

    /// <summary>Queues files once the window has loaded, so that the settings dialog can be shown if it is needed.</summary>
    public void OpenWhenLoaded(IReadOnlyList<string> paths)
    {
        List<string> files = [.. paths.Where(File.Exists).Select(Path.GetFullPath)];
        if (files.Count > 0 && Content is FrameworkElement root)
        {
            root.Loaded += (_, _) => Enqueue(files);
        }
    }

    //Upload area.

    private async void DropZone_DragOver(object sender, DragEventArgs e)
    {
        if (!e.DataView.Contains(StandardDataFormats.StorageItems))
        {
            e.AcceptedOperation = DataPackageOperation.None;
            return;
        }

        Microsoft.UI.Xaml.DragOperationDeferral deferral = e.GetDeferral();
        try
        {
            IReadOnlyList<IStorageItem> items = await e.DataView.GetStorageItemsAsync();
            bool any = items.Any(i => i is IStorageFile && OfficeReflower.IsSupported(i.Name));
            e.AcceptedOperation = any ? DataPackageOperation.Copy : DataPackageOperation.None;
            e.DragUIOverride.Caption = any ? "Reflow" : "Only Word documents and Excel workbooks";
            e.DragUIOverride.IsCaptionVisible = true;
            Highlight(any);
        }
        finally
        {
            deferral.Complete();
        }
    }

    private void DropZone_DragLeave(object sender, DragEventArgs e)
    {
        Highlight(false);
    }

    private async void DropZone_Drop(object sender, DragEventArgs e)
    {
        Highlight(false);
        if (e.DataView.Contains(StandardDataFormats.StorageItems))
        {
            IReadOnlyList<IStorageItem> items = await e.DataView.GetStorageItemsAsync();
            Enqueue(items.OfType<IStorageFile>().Select(file => file.Path));
        }
    }

    private async void ChooseFiles_Click(object sender, RoutedEventArgs e)
    {
        FileOpenPicker picker = new(AppWindow.Id) { SuggestedStartLocation = PickerLocationId.DocumentsLibrary };
        picker.FileTypeFilter.Add(".docx");
        picker.FileTypeFilter.Add(".docm");
        picker.FileTypeFilter.Add(".xlsx");
        picker.FileTypeFilter.Add(".xlsm");
        IReadOnlyList<PickFileResult> files = await picker.PickMultipleFilesAsync();
        Enqueue(files.Select(file => file.Path));
    }

    private void Highlight(bool on)
    {
        DropOutline.Stroke = (Brush)Application.Current.Resources[on ? "AccentFillColorDefaultBrush" : "ControlStrongStrokeColorDefaultBrush"];
        DropText.Text = on ? "Release to reflow" : "Drop Word or Excel files here";
    }

    //Processing, one file at a time.

    private void Enqueue(IEnumerable<string> paths)
    {
        bool alsoPdf = AlsoPdf.IsChecked == true;
        foreach (string path in paths)
        {
            ResultItem item = new(Path.GetFileName(path), Path.GetDirectoryName(path) ?? string.Empty);
            Items.Add(item);
            ResultsList.ScrollIntoView(item);
            if (OfficeReflower.IsSupported(path))
            {
                _pending.Enqueue((path, item, alsoPdf));
            }
            else
            {
                item.Fail("Not a Word document or an Excel workbook, so there is nothing to reflow.");
            }
        }
        _ = ProcessAsync();
    }

    private async Task ProcessAsync()
    {
        if (_processing)
        {
            return;
        }
        _processing = true;
        try
        {
            while (_pending.TryDequeue(out (string Path, ResultItem Item, bool AlsoPdf) job))
            {
                await ProcessOneAsync(job.Path, job.Item, job.AlsoPdf);
            }
        }
        finally
        {
            _processing = false;
        }
    }

    private async Task ProcessOneAsync(string path, ResultItem item, bool alsoPdf)
    {
        try
        {
            SignIn? signIn = await EnsureSignInAsync();
            if (signIn == null)
            {
                //Cancelled: fail everything waiting rather than asking again for each file.
                const string message = "Reflow needs an app registration to sign in with: choose Settings (the gear) and enter it, then drop the file again.";
                item.Fail(message);
                while (_pending.TryDequeue(out (string Path, ResultItem Item, bool AlsoPdf) waiting))
                {
                    waiting.Item.Fail(message);
                }
                return;
            }

            item.Start(signIn.IsSignedIn ? "Signing in…" : "Signing in: finish in your browser…");
            TokenCredential credential = await signIn.GetCredentialAsync();
            await ShowAccountAsync();

            item.Start(OfficeReflower.IsWorkbook(path) ? "Recalculating…" : "Reflowing…");
            byte[] file = await File.ReadAllBytesAsync(path);
            OfficeReflower reflower = new(Http, credential);
            IReadOnlyList<ReflowOutput> outputs = await Task.Run(() => reflower.ReflowAsync(file, Path.GetFileName(path), alsoPdf));

            int index = Items.IndexOf(item);
            for (int i = 0; i < outputs.Count; i++)
            {
                ReflowOutput output = outputs[i];
                ResultItem row = item;
                if (i > 0)
                {
                    row = new ResultItem(output.FileName, item.SourceFolder);
                    Items.Insert(index + i, row);
                }
                string saved = await ResultStore.SaveAsync(output.FileName, output.Content);
                await row.CompleteAsync(output.FileName, saved, Describe(path, output, i), output.Warnings);
            }
        }
        catch (ReflowException e)
        {
            item.Fail(e.Message);
        }
        catch (AuthenticationFailedException e)
        {
            item.Fail("Sign-in failed: " + FirstLine(e.Message));
        }
        catch (OperationCanceledException)
        {
            item.Fail("The sign-in was not finished in the browser. Drop the file again to retry.");
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            item.Fail("Could not read or save the file: " + e.Message);
        }
        catch (HttpRequestException e)
        {
            item.Fail("Could not reach Microsoft Graph: " + e.Message);
        }
    }

    private static string Describe(string source, ReflowOutput output, int index)
    {
        if (OfficeReflower.IsWorkbook(source))
        {
            return "Recalculated: every formula's value is current.";
        }
        if (index > 0)
        {
            return "PDF of the reflowed document.";
        }

        string text = output.Conversions == 0
            ? "Nothing to fill in: the document has no page-number fields."
            : string.Format(CultureInfo.InvariantCulture, "Reflowed after {0} conversion(s).", output.Conversions);
        if (output.Stable == false)
        {
            text += " The page numbers were still moving; check them.";
        }
        if (output.Warnings.Count > 0)
        {
            text += string.Format(CultureInfo.InvariantCulture, " {0} warning(s).", output.Warnings.Count);
        }
        return text;
    }

    private static string FirstLine(string message)
    {
        int end = message.IndexOfAny(['\r', '\n']);
        return end < 0 ? message : message[..end];
    }

    //Sign-in.

    private async Task<SignIn?> EnsureSignInAsync()
    {
        if (_signIn == null && await AskForSettingsAsync() is AppSettings settings)
        {
            _settings = settings;
            _signIn = new SignIn(settings);
        }
        return _signIn;
    }

    private async Task<AppSettings?> AskForSettingsAsync()
    {
        if (_dialogOpen)
        {
            return null;
        }
        _dialogOpen = true;
        try
        {
            return await new SettingsDialog(Content.XamlRoot, _settings).AskAsync();
        }
        finally
        {
            _dialogOpen = false;
        }
    }

    private async Task ShowAccountAsync()
    {
        if (_signIn != null)
        {
            await _signIn.LoadAsync();
        }
        string? name = _signIn?.UserName;
        AccountText.Text = name == null ? "Not signed in" : "Signed in as " + name;
        SignOutButton.Visibility = name == null ? Visibility.Collapsed : Visibility.Visible;
    }

    private async void SignOut_Click(object sender, RoutedEventArgs e)
    {
        _signIn?.SignOut();
        await ShowAccountAsync();
    }

    private async void Settings_Click(object sender, RoutedEventArgs e)
    {
        if (await AskForSettingsAsync() is AppSettings settings && settings != _settings)
        {
            //Another app registration or tenant: the saved account belongs to the old one.
            _signIn?.SignOut();
            _settings = settings;
            _signIn = new SignIn(settings);
            await ShowAccountAsync();
        }
    }

    //Download area.

    private void ResultsList_DragItemsStarting(object sender, DragItemsStartingEventArgs e)
    {
        List<IStorageItem> files = [.. e.Items.OfType<ResultItem>().Select(item => item.File).OfType<StorageFile>()];
        if (files.Count == 0)
        {
            e.Cancel = true;
            return;
        }
        e.Data.SetStorageItems(files, readOnly: true);
        e.Data.RequestedOperation = DataPackageOperation.Copy;
    }

    private void Open_Click(object sender, RoutedEventArgs e)
    {
        if (ItemOf(sender)?.Path is string path)
        {
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
        }
    }

    private void ShowInFolder_Click(object sender, RoutedEventArgs e)
    {
        if (ItemOf(sender)?.Path is string path)
        {
            Process.Start(new ProcessStartInfo("explorer.exe", "/select,\"" + path + "\"") { UseShellExecute = true });
        }
    }

    private async void SaveAs_Click(object sender, RoutedEventArgs e)
    {
        if (ItemOf(sender) is not { Path: string path } item)
        {
            return;
        }

        string extension = Path.GetExtension(item.FileName);
        FileSavePicker picker = new(AppWindow.Id)
        {
            SuggestedFileName = Path.GetFileNameWithoutExtension(item.FileName),
            DefaultFileExtension = extension,
            SuggestedStartLocation = PickerLocationId.DocumentsLibrary,
        };
        if (Directory.Exists(item.SourceFolder))
        {
            picker.SuggestedFolder = item.SourceFolder;
        }
        picker.FileTypeChoices.Add(KindOf(extension), [extension]);

        PickFileResult? target = await picker.PickSaveFileAsync();
        if (target == null)
        {
            return;
        }
        try
        {
            File.Copy(path, target.Path, overwrite: true);
        }
        catch (Exception x) when (x is IOException or UnauthorizedAccessException)
        {
            await new ContentDialog
            {
                XamlRoot = Content.XamlRoot,
                Title = "Could not save the file",
                Content = x.Message + " If it is open in Word or Excel, close it and try again.",
                CloseButtonText = "OK",
            }.ShowAsync();
        }
    }

    private void Clear_Click(object sender, RoutedEventArgs e)
    {
        foreach (ResultItem item in Items.Where(item => item.IsFinished).ToList())
        {
            Items.Remove(item);
            if (item.Path != null)
            {
                ResultStore.Delete(item.Path);
            }
        }
    }

    private static ResultItem? ItemOf(object sender)
    {
        return (sender as FrameworkElement)?.DataContext as ResultItem;
    }

    private static string KindOf(string extension)
    {
        return extension.ToLowerInvariant() switch
        {
            ".pdf" => "PDF",
            ".xlsx" or ".xlsm" => "Excel workbook",
            _ => "Word document",
        };
    }

    [DllImport("user32.dll")]
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    private static extern uint GetDpiForWindow(IntPtr hwnd);
}
