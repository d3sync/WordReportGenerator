using System.Globalization;
using System.Windows;
using System.Windows.Data;

namespace WordReportGenerator;

/// <summary>
/// Converts <c>false</c> → <see cref="Visibility.Visible"/> and <c>true</c> → <see cref="Visibility.Collapsed"/>.
/// </summary>
public sealed class InverseBoolToVisibilityConverter : IValueConverter
{
    public object Convert(object value, Type targetType, object parameter, CultureInfo culture) =>
        value is true ? Visibility.Collapsed : Visibility.Visible;

    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) =>
        value is Visibility.Collapsed;
}
