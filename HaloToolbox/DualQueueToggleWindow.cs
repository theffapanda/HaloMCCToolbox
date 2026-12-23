using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;

namespace HaloToolbox;

/// <summary>
/// The QUEUE switch (search without MCC), shown over MCC beside the Multi Queue overlay. Unlike the overlay it takes clicks, but it never takes
/// focus: MCC stays the window in front, which the menu switch needs.
/// It is kept out of the parts of the picture the menu switch reads (the menu column on the left, the middle and the bottom left),
/// because those readings are taken from the screen, overlays included.
/// </summary>
internal sealed class DualQueueToggleWindow : Window
{
    private static readonly Brush On = Frozen(0x32, 0xD0, 0x6E), Off = Frozen(0x8E, 0xA4, 0xB8), Text = Frozen(0xE7, 0xF5, 0xFF);
    private readonly Border _frame, _autoFrame;
    private readonly TextBlock _label = new() { FontFamily = new FontFamily("Consolas"), FontSize = 15, FontWeight = FontWeights.Bold, Foreground = Text };
    private readonly TextBlock _state = new() { FontFamily = new FontFamily("Consolas"), FontSize = 12, Margin = new Thickness(0, 1, 0, 0) };
    private readonly TextBlock _autoLabel = new() { FontFamily = new FontFamily("Consolas"), FontSize = 15, FontWeight = FontWeights.Bold, Foreground = Text, Text = "AUTO-SWITCH" };
    private readonly TextBlock _autoState = new() { FontFamily = new FontFamily("Consolas"), FontSize = 12, Margin = new Thickness(0, 1, 0, 0) };

    /// <summary>The player clicked it.</summary>
    public event Action? Toggled;
    /// <summary>The player clicked Auto-switch: changing it here leaves MCC the window in front, which the menu switch needs.</summary>
    public event Action? AutoSwitchToggled;

    public DualQueueToggleWindow()
    {
        Title = "Search without MCC switch";
        WindowStyle = WindowStyle.None;
        AllowsTransparency = true;
        Background = Brushes.Transparent;
        ResizeMode = ResizeMode.NoResize;
        ShowActivated = false;
        ShowInTaskbar = false;
        Topmost = true;
        Focusable = false;
        SizeToContent = SizeToContent.WidthAndHeight;
        Cursor = Cursors.Hand;
        var lines = new StackPanel();
        lines.Children.Add(_label);
        lines.Children.Add(_state);
        _frame = new Border
        {
            Background = new SolidColorBrush(Color.FromArgb(0xE6, 0x10, 0x1A, 0x24)),
            BorderThickness = new Thickness(2), CornerRadius = new CornerRadius(4), Padding = new Thickness(12, 6, 12, 6), Child = lines,
            ToolTip = "QUEUE: while on, the Toolbox searches every ticked queue whenever MCC sits at its menu.",
        };
        var autoLines = new StackPanel();
        autoLines.Children.Add(_autoLabel);
        autoLines.Children.Add(_autoState);
        _autoFrame = new Border
        {
            Background = _frame.Background, BorderThickness = new Thickness(2), CornerRadius = new CornerRadius(4), Padding = new Thickness(12, 6, 12, 6),
            Margin = new Thickness(6, 0, 0, 0), Child = autoLines,
            ToolTip = "Auto-switch: experimental. Presses MCC's menu keys for you when a match is found, so let go of the controls while it works.\nA ranked switch that fails may count as quitting. It is unknown how Easy Anti-Cheat treats this.",
        };
        var both = new StackPanel { Orientation = Orientation.Horizontal };
        both.Children.Add(_frame);
        both.Children.Add(_autoFrame);
        Content = both;
        _label.Text = "QUEUE";
        SourceInitialized += (_, _) =>
        {
            var handle = new WindowInteropHelper(this).Handle;
            SetWindowLong(handle, -20, GetWindowLong(handle, -20) | 0x80 | 0x08000000); // tool window, never activated
            HwndSource.FromHwnd(handle)?.AddHook(KeepFocusOnMcc);
        };
        _frame.MouseLeftButtonUp += (_, e) =>
        {
            e.Handled = true;
            Toggled?.Invoke();
        };
        _autoFrame.MouseLeftButtonUp += (_, e) =>
        {
            e.Handled = true;
            AutoSwitchToggled?.Invoke();
        };
    }

    // A click must not take focus from MCC: the menu switch only presses keys while MCC is the window in front.
    private static IntPtr KeepFocusOnMcc(IntPtr window, int message, IntPtr w, IntPtr l, ref bool handled)
    {
        const int MouseActivate = 0x0021, NoActivate = 3;
        if (message != MouseActivate) return IntPtr.Zero;
        handled = true;
        return NoActivate;
    }

    /// <summary>Shows whether it is on, whether the Toolbox is searching right now, and whether Auto-switch is on.</summary>
    public void Render(bool on, bool searching, bool autoSwitch)
    {
        _autoFrame.BorderBrush = _autoState.Foreground = autoSwitch ? On : Off;
        _autoState.Text = autoSwitch ? "ON · presses the menus" : "OFF · you switch by hand";
        _frame.BorderBrush = on ? On : Off;
        _state.Text = !on ? "OFF · click to turn on" : searching ? "ON · searching" : "ON · waits for MCC's menu";
        _state.Foreground = on ? On : Off;
    }

    /// <summary>
    /// Puts it to the right of the overlay's top edge, or at the top centre of MCC when the overlay is hidden, inside MCC's window.
    /// <paramref name="overlay"/> and <paramref name="game"/> are in screen units of this window.
    /// </summary>
    public void Place(Rect? overlay, Rect game)
    {
        if (!IsVisible) Show();
        UpdateLayout();
        double left = overlay is { } beside ? beside.Right + 8 : game.Left + game.Width / 2 - ActualWidth / 2;
        double top = overlay is { } at ? at.Top : game.Top + 50;
        Left = Math.Max(game.Left, Math.Min(left, game.Right - ActualWidth));
        Top = Math.Max(game.Top, Math.Min(top, game.Bottom - ActualHeight));
    }

    private static Brush Frozen(byte r, byte g, byte b)
    {
        var brush = new SolidColorBrush(Color.FromRgb(r, g, b));
        brush.Freeze();
        return brush;
    }

    [DllImport("user32.dll")] private static extern int GetWindowLong(IntPtr window, int index);
    [DllImport("user32.dll")] private static extern int SetWindowLong(IntPtr window, int index, int value);
}
