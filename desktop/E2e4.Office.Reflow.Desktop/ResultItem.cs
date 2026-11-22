using System.ComponentModel;
using System.Runtime.CompilerServices;

using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Media;

using Windows.Storage;

namespace E2e4.Office.Reflow.Desktop;

/// <summary>Where a row in the results list is.</summary>
public enum ResultState
{
    Waiting,
    Working,
    Done,
    Failed,
}

/// <summary>One row in the results list: a file being worked on, a finished file, or one that failed.</summary>
public sealed class ResultItem : INotifyPropertyChanged
{
    private ResultState _state = ResultState.Waiting;
    private string _status = "Waiting…";
    private string _warnings = string.Empty;

    public ResultItem(string fileName, string sourceFolder)
    {
        FileName = fileName;
        SourceFolder = sourceFolder;
    }

    public event PropertyChangedEventHandler? PropertyChanged;

    public string FileName { get; private set; }

    /// <summary>The folder the original came from: where Save as starts.</summary>
    public string SourceFolder { get; }

    /// <summary>The finished file, in <see cref="ResultStore"/>.</summary>
    public string? Path { get; private set; }

    /// <summary>The finished file, for dragging out.</summary>
    public StorageFile? File { get; private set; }

    public ResultState State
    {
        get => _state;
        private set
        {
            _state = value;
            Changed();
            Changed(nameof(IsWorking));
            Changed(nameof(IsDone));
            Changed(nameof(IconVisibility));
            Changed(nameof(Glyph));
            Changed(nameof(IconBrush));
            Changed(nameof(ActionsVisibility));
        }
    }

    public string Status
    {
        get => _status;
        private set
        {
            _status = value;
            Changed();
        }
    }

    /// <summary>The warnings, one per line; empty when there are none.</summary>
    public string Warnings
    {
        get => _warnings;
        private set
        {
            _warnings = value;
            Changed();
            Changed(nameof(WarningsVisibility));
        }
    }

    public bool IsWorking => _state is ResultState.Waiting or ResultState.Working;

    public bool IsFinished => !IsWorking;

    public bool IsDone => _state == ResultState.Done;

    public Visibility IconVisibility => IsWorking ? Visibility.Collapsed : Visibility.Visible;

    public Visibility ActionsVisibility => _state == ResultState.Done ? Visibility.Visible : Visibility.Collapsed;

    public Visibility WarningsVisibility => _warnings.Length > 0 ? Visibility.Visible : Visibility.Collapsed;

    public string Glyph => char.ConvertFromUtf32(_state == ResultState.Failed ? 0xEA39 : 0xE73E); //ErrorBadge, CheckMark (Segoe Fluent Icons)

    public Brush? IconBrush => Application.Current.Resources[_state == ResultState.Failed ? "SystemFillColorCriticalBrush" : "SystemFillColorSuccessBrush"] as Brush;

    public void Start(string status)
    {
        State = ResultState.Working;
        Status = status;
    }

    public async Task CompleteAsync(string fileName, string path, string status, IReadOnlyList<string> warnings)
    {
        FileName = fileName;
        Changed(nameof(FileName));
        Path = path;
        File = await StorageFile.GetFileFromPathAsync(path);
        Warnings = string.Join(Environment.NewLine, warnings);
        Status = status;
        State = ResultState.Done;
    }

    public void Fail(string message)
    {
        Status = message;
        State = ResultState.Failed;
    }

    private void Changed([CallerMemberName] string? name = null)
    {
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
    }
}
