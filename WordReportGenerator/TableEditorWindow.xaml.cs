using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;

namespace WordReportGenerator;

public partial class TableEditorWindow : Window
{
    private readonly PlaceholderEntry _entry;
    private readonly ObservableCollection<string> _columns;
    private readonly ObservableCollection<ObservableDictionary> _rows;

    public TableEditorWindow(PlaceholderEntry entry)
    {
        ArgumentNullException.ThrowIfNull(entry);

        InitializeComponent();

        _entry = entry;
        _columns = entry.TableColumns!;
        _rows = entry.TableData!;

        TableGrid.ItemsSource = _rows;
        RebuildColumns();
    }

    private void AddColumn_Click(object sender, RoutedEventArgs e)
    {
        var name = NewColumnBox.Text.Trim();
        if (string.IsNullOrWhiteSpace(name))
        {
            MessageBox.Show("Enter a column name.", "Column Name Required",
                MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        if (_columns.Contains(name))
        {
            MessageBox.Show($"Column \"{name}\" already exists.", "Duplicate Column",
                MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        _columns.Add(name);
        NewColumnBox.Clear();
        RebuildColumns();
    }

    private void RemoveColumn_Click(object sender, RoutedEventArgs e)
    {
        if (_columns.Count == 0)
            return;

        _columns.RemoveAt(_columns.Count - 1);
        RebuildColumns();
    }

    private void AddRow_Click(object sender, RoutedEventArgs e)
    {
        _rows.Add(new ObservableDictionary());
    }

    private void RemoveRow_Click(object sender, RoutedEventArgs e)
    {
        if (TableGrid.SelectedItem is ObservableDictionary row)
        {
            _rows.Remove(row);
        }
        else if (_rows.Count > 0)
        {
            _rows.RemoveAt(_rows.Count - 1);
        }
    }

    private void Ok_Click(object sender, RoutedEventArgs e)
    {
        TableGrid.CommitEdit();
        _entry.NotifyTableChanged();
        DialogResult = true;
    }

    /// <summary>
    /// Rebuilds the DataGrid columns to reflect the current column list.
    /// Each column uses a custom binding via CellEditEnding to write into the ObservableDictionary.
    /// </summary>
    private void RebuildColumns()
    {
        TableGrid.Columns.Clear();

        foreach (var colName in _columns)
        {
            var col = new DataGridTextColumn
            {
                Header = colName,
                Width = new DataGridLength(1, DataGridLengthUnitType.Star),
                Binding = new Binding($"[{colName}]")
                {
                    Mode = BindingMode.TwoWay,
                    UpdateSourceTrigger = UpdateSourceTrigger.LostFocus
                }
            };

            TableGrid.Columns.Add(col);
        }
    }
}
