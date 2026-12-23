using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;

namespace HaloToolbox;

/// <summary>
/// Shows every search over MCC, and a large countdown when the player has to switch queue.
/// MCC's own menu can only ever show its own search. Never takes focus, and takes clicks only while being moved.
/// </summary>
internal sealed class DualQueueOverlayWindow : Window
{
    private static readonly Brush Text = Frozen(0xE7, 0xF5, 0xFF), Muted = Frozen(0x8E, 0xA4, 0xB8), Alert = Frozen(0xFF, 0xD1, 0x4A);
    private readonly StackPanel _lines = new();
    private readonly Border _frame;
    private Point? _anchor = App.LoadMultiQueueOverlayPosition(); // where the player put its top centre, as fractions of MCC's window
    private bool _moveMode, _dragging;

    public DualQueueOverlayWindow()
    {
        Title = "Double queue overlay";
        WindowStyle = WindowStyle.None;
        AllowsTransparency = true;
        Background = Brushes.Transparent;
        ResizeMode = ResizeMode.NoResize;
        ShowActivated = false;
        ShowInTaskbar = false;
        Topmost = true;
        IsHitTestVisible = false;
        SizeToContent = SizeToContent.WidthAndHeight;
        Content = _frame = new Border
        {
            Background = new SolidColorBrush(Color.FromArgb(0xE6, 0x10, 0x1A, 0x24)),
            BorderThickness = new Thickness(2), CornerRadius = new CornerRadius(4), Padding = new Thickness(18, 12, 18, 12), Child = _lines,
        };
        SourceInitialized += (_, _) => ApplyClickThrough();
        MouseLeftButtonDown += (_, _) => Drag();
    }

    /// <summary>Lets the player drag the overlay. Otherwise every click goes through it to the game.</summary>
    public void SetMoveMode(bool enabled)
    {
        if (_moveMode == enabled) return;
        _moveMode = enabled;
        IsHitTestVisible = enabled;
        Cursor = enabled ? Cursors.SizeAll : Cursors.Arrow;
        ApplyClickThrough();
    }

    private void ApplyClickThrough()
    {
        var handle = new WindowInteropHelper(this).Handle;
        if (handle == IntPtr.Zero) return; // not shown yet
        const int noClicks = 0x20 | 0x08000000; // click-through, no activation
        int style = GetWindowLong(handle, -20) | 0x80; // tool window
        SetWindowLong(handle, -20, _moveMode ? style & ~noClicks : style | noClicks);
    }

    private void Drag()
    {
        if (!_moveMode) return;
        _dragging = true;
        try { DragMove(); }
        finally { _dragging = false; }
        if (GameArea() is not { Width: > 0, Height: > 0 } game) return;
        // The top centre is kept, because the overlay changes size with what it shows.
        _anchor = new Point((Left + ActualWidth / 2 - game.Left) / game.Width, (Top - game.Top) / game.Height);
        App.SaveMultiQueueOverlayPosition(_anchor.Value);
    }

    /// <summary>Stands in for a search while the player moves the overlay and nothing is running.</summary>
    public void RenderSample()
    {
        _lines.Children.Clear();
        _frame.BorderBrush = Frozen(0x00, 0xC8, 0xFF);
        Add("MULTI QUEUE", 22, Text, true);
        Add("Drag to move", 16, Muted, true);
    }

    /// <summary>Redraws the overlay. <paramref name="held"/> is the match waiting for the player to switch, if any,
    /// and <paramref name="moving"/> the one MCC is joining.</summary>
    public void Render(IReadOnlyList<DualQueue.QueueRow> rows, (string Queue, string Match, double SecondsLeft, bool Automatic)? held, (string Queue, string Match)? moving, string status,
        (string Queue, string Instead)? ownMatch = null)
    {
        _lines.Children.Clear();
        _frame.BorderBrush = held is null && moving is null && ownMatch is null ? Frozen(0x50, 0x6A, 0x7E) : Alert;
        if (held is null && ownMatch is { } own)
        {
            Add("JOINING", 22, Alert, true);
            Add(own.Queue, 34, Alert, true);
            Add("MCC's own search found another match first", 18, Text, true);
            if (own.Instead.Length > 0) Add($"Not {own.Instead.Replace("\n", "; ")}", 18, Text, true);
            Add("Its mode is picked from MCC's ticks", 16, Muted, true);
            return;
        }
        if (held is { } match)
        {
            if (match.Automatic)
            {
                Add("MATCH FOUND", 40, Alert, true);
                AddMatch(match.Queue, match.Match);
                Add("HANDS OFF, SWITCHING MCC", 22, Alert, true);
                return;
            }
            Add($"MATCH FOUND   {Math.Ceiling(match.SecondsLeft):0}", 40, Alert, true);
            Add("Cancel, then search this NOW:", 18, Text, true);
            AddMatch(match.Queue, match.Match);
            return;
        }
        if (moving is { } next)
        {
            Add("JOINING", 22, Alert, true);
            AddMatch(next.Queue, next.Match);
            return;
        }
        foreach (var row in rows)
        {
            bool live = row.State == "searching";
            Add($"{(live ? "●" : "○")} {row.Name}  {row.State.ToUpperInvariant()}", 16, live ? Brushes.LimeGreen : Muted, true);
        }
        // The rows already say SEARCHING: only what the status adds to that is shown.
        if (rows.Count > 0 && status.StartsWith("Searching.", StringComparison.Ordinal)) status = status["Searching.".Length..].Trim();
        if (status.Length > 0) Add(status, 13, Text, false);
    }

    // The match can have several possible modes, or none yet: reading them takes about half a second.
    private void AddMatch(string queue, string match)
    {
        Add(queue, 34, Alert, true);
        string[] games = match.Split('\n', StringSplitOptions.RemoveEmptyEntries);
        if (games.Length > 1 || match.Contains(',')) Add("One of these:", 18, Text, false);
        foreach (string game in games.Take(3)) Add(game, 26, Text, true);
        if (games.Length > 3) Add($"or {games.Length - 3} more games", 18, Text, false);
    }

    /// <summary>Puts the overlay at the top centre of MCC's window. Returns false when MCC has no visible window.</summary>
    public bool PlaceOverMcc()
    {
        if (_dragging) return true;
        if (GameArea() is null) return false;
        if (!IsVisible) Show();
        UpdateLayout();
        if (GameArea() is not { } game) return false; // again: the screen's scale is only known once shown
        double left = game.Left + game.Width * (_anchor?.X ?? 0.5) - ActualWidth / 2;
        double top = game.Top + (_anchor is { } anchor ? game.Height * anchor.Y : 50);
        Left = Math.Max(game.Left, Math.Min(left, game.Right - ActualWidth));
        Top = Math.Max(game.Top, Math.Min(top, game.Bottom - ActualHeight));
        return true;
    }

    /// <summary>Where the overlay is, while it is shown.</summary>
    public Rect? Shown => IsVisible ? new Rect(Left, Top, ActualWidth, ActualHeight) : null;

    // MCC's window in WPF units, or null when it has no visible window.
    private Rect? GameArea() => GameArea(this);

    /// <summary>MCC's window in the WPF units of <paramref name="window"/> (which must have been shown once), or null when MCC has no visible window.</summary>
    public Rect? GameArea(Visual window)
    {
        IntPtr game = _gameWindow.Get(FindMccWindow);
        if (game == IntPtr.Zero || IsIconic(game) || !GetWindowRect(game, out var rect)) return null;
        var scale = PresentationSource.FromVisual(window)?.CompositionTarget?.TransformFromDevice ?? Matrix.Identity;
        return new Rect(scale.Transform(new Point(rect.Left, rect.Top)), scale.Transform(new Point(rect.Right, rect.Bottom)));
    }

    private readonly MccWindowCache _gameWindow = new(TimeSpan.FromSeconds(5), TimeSpan.FromSeconds(1));

    // The main window of a running MCC (Steam or Microsoft Store), from the shared process cache.
    private static IntPtr FindMccWindow()
    {
        foreach (var info in MccProcessTracker.GetProcesses())
        {
            try
            {
                using var process = Process.GetProcessById(info.Id);
                if (process.MainWindowHandle != IntPtr.Zero) return process.MainWindowHandle;
            }
            catch { /* exited since the cached scan */ }
        }
        return IntPtr.Zero;
    }

    private void Add(string text, double size, Brush brush, bool bold) => _lines.Children.Add(new TextBlock
    {
        Text = text, FontSize = size, Foreground = brush, FontFamily = new FontFamily("Consolas"), MaxWidth = 620, TextWrapping = TextWrapping.Wrap, TextAlignment = TextAlignment.Center,
        FontWeight = bold ? FontWeights.Bold : FontWeights.Normal, HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, 2, 0, 2),
    });

    private static Brush Frozen(byte r, byte g, byte b)
    {
        var brush = new SolidColorBrush(Color.FromRgb(r, g, b));
        brush.Freeze();
        return brush;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeRect { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr window, out NativeRect rect);
    [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr window);
    [DllImport("user32.dll")] private static extern int GetWindowLong(IntPtr window, int index);
    [DllImport("user32.dll")] private static extern int SetWindowLong(IntPtr window, int index, int value);
}
