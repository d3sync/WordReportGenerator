using System.Collections.ObjectModel;
using System.ComponentModel;

namespace WordReportGenerator;

/// <summary>
/// Represents a placeholder found in the Word template and the value to replace it with.
/// Regular placeholders use <see cref="Value"/>; table placeholders use <see cref="TableData"/>.
/// </summary>
public sealed class PlaceholderEntry : INotifyPropertyChanged
{
    private string _value = string.Empty;

    public PlaceholderEntry(string name, bool isTable = false)
    {
        Name = name;
        IsTable = isTable;

        if (isTable)
        {
            TableColumns = new ObservableCollection<string>(["Column1"]);
            TableData = [];
        }
    }

    /// <summary>
    /// The placeholder token as it appears in the template (e.g. "[CustomerName]" or "[Table:Items]").
    /// </summary>
    public string Name { get; }

    /// <summary>
    /// Whether this placeholder represents a table rather than a simple text value.
    /// </summary>
    public bool IsTable { get; }

    /// <summary>
    /// Display-friendly label for the placeholder (strips the "Table:" prefix for tables).
    /// </summary>
    public string DisplayName => IsTable ? Name.Replace("[Table:", "[") : Name;

    /// <summary>
    /// The replacement value entered by the user (only for non-table placeholders).
    /// </summary>
    public string Value
    {
        get => _value;
        set
        {
            if (_value == value) return;
            _value = value;
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Value)));
        }
    }

    /// <summary>
    /// Column definitions for the table.
    /// </summary>
    public ObservableCollection<string>? TableColumns { get; }

    /// <summary>
    /// Row data for the table. Each row is a dictionary mapping column name → cell value.
    /// </summary>
    public ObservableCollection<ObservableDictionary>? TableData { get; }

    /// <summary>
    /// Summary text shown in the main grid for table placeholders.
    /// </summary>
    public string TableSummary =>
        IsTable ? $"{TableData?.Count ?? 0} rows, {TableColumns?.Count ?? 0} columns" : string.Empty;

    /// <summary>
    /// Raises PropertyChanged for the table summary after edits.
    /// </summary>
    public void NotifyTableChanged()
    {
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(TableSummary)));
    }

    public event PropertyChangedEventHandler? PropertyChanged;
}

/// <summary>
/// A dictionary wrapper that implements INotifyPropertyChanged for WPF binding.
/// Used as a row in the table editor.
/// </summary>
public sealed class ObservableDictionary : INotifyPropertyChanged
{
    private readonly Dictionary<string, string> _data = new(StringComparer.Ordinal);

    public string this[string key]
    {
        get => _data.TryGetValue(key, out var val) ? val : string.Empty;
        set
        {
            _data[key] = value;
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs($"Item[{key}]"));
        }
    }

    public IReadOnlyDictionary<string, string> Data => _data;

    public event PropertyChangedEventHandler? PropertyChanged;
}
