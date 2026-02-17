using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;

namespace WordReportGenerator;

public partial class MainWindow : Window
{
    private string? _templatePath;
    private readonly ObservableCollection<PlaceholderEntry> _placeholders = [];

    public MainWindow()
    {
        InitializeComponent();
        PlaceholderGrid.ItemsSource = _placeholders;
    }

    private void BrowseButton_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Filter = "Word Documents (*.docx)|*.docx",
            Title = "Select a Word Template"
        };

        if (dialog.ShowDialog(this) is not true)
            return;

        _templatePath = dialog.FileName;
        TemplatePathBox.Text = _templatePath;
        StatusText.Text = string.Empty;

        LoadPlaceholders();
    }

    private void LoadPlaceholders()
    {
        _placeholders.Clear();
        GenerateButton.IsEnabled = false;

        if (string.IsNullOrWhiteSpace(_templatePath))
            return;

        try
        {
            var names = TemplateService.ExtractPlaceholders(_templatePath);

            if (names.Count == 0)
            {
                MessageBox.Show(
                    "No placeholders found in the template.\n\n" +
                    "Placeholders should be in the format [PlaceholderName] or [Table:TableName].",
                    "No Placeholders",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
                return;
            }

            foreach (var name in names)
            {
                var isTable = name.StartsWith("[Table:", StringComparison.OrdinalIgnoreCase);
                _placeholders.Add(new PlaceholderEntry(name, isTable));
            }

            GenerateButton.IsEnabled = true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"Failed to read template:\n{ex.Message}",
                "Error",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
        }
    }

    private void EditTable_Click(object sender, RoutedEventArgs e)
    {
        if (sender is Button { Tag: PlaceholderEntry entry })
        {
            var editor = new TableEditorWindow(entry) { Owner = this };
            editor.ShowDialog();
        }
    }

    private void GenerateButton_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrWhiteSpace(_templatePath))
            return;

        // Commit any pending cell edits
        PlaceholderGrid.CommitEdit();

        try
        {
            var outputPath = TemplateService.GenerateDocument(_templatePath, _placeholders.ToList());

            StatusText.Text = "✓ Report generated!";

            // Open the generated file with the default application
            Process.Start(new ProcessStartInfo(outputPath) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            StatusText.Text = string.Empty;
            MessageBox.Show(
                $"Failed to generate report:\n{ex.Message}",
                "Error",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
        }
    }
}
