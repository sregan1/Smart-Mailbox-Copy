using System.Windows;

namespace SmartMailboxCopy.App;

/// <summary>A message or yes/no question in the app's own look (follows light and dark). Replaces the stock MessageBox.</summary>
public partial class ThemedMessage : Window
{
    private ThemedMessage() => InitializeComponent();

    /// <summary>Shows the message. With yesNo it returns whether Yes was chosen; a plain message returns true when closed with OK.</summary>
    /// <param name="defaultNo">For a confirmation that starts something: Enter and Escape both mean No.</param>
    public static bool Show(Window? owner, string text, string title, bool yesNo = false, bool warning = false, bool defaultNo = true)
    {
        var d = new ThemedMessage { Title = title };
        if (owner != null && owner.IsLoaded) d.Owner = owner; else d.WindowStartupLocation = WindowStartupLocation.CenterScreen;
        d.Message.Text = text;
        d.Glyph.Text = warning ? "" : yesNo ? "" : "";
        if (warning) d.Glyph.Foreground = ThemeManager.Brush("WarningBrush");
        if (yesNo)
        {
            d.OkButton.Visibility = Visibility.Collapsed;
            d.YesButton.IsDefault = !defaultNo; d.NoButton.IsDefault = defaultNo;
        }
        else
        {
            d.YesButton.Visibility = d.NoButton.Visibility = Visibility.Collapsed;
            d.OkButton.Visibility = Visibility.Visible;
        }
        return d.ShowDialog() == true;
    }

    private void Yes_Click(object s, RoutedEventArgs e) => DialogResult = true;
    private void No_Click(object s, RoutedEventArgs e) => DialogResult = false;
}
