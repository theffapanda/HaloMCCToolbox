using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.WindowsRuntime;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Windows.Graphics.Imaging;
using Windows.Media.Ocr;
using BitmapFrame = System.Windows.Media.Imaging.BitmapFrame;

namespace HaloToolbox;

/// <summary>
/// Moves MCC to another queue, social or ranked, by pressing its own menu keys, as the player would. Uses Windows' normal SendInput,
/// does not hide where the presses come from, and never opens MCC's process, memory or files.
/// Every press first checks that MCC is the window in front, and brings it there when it is not. Which menu is open, which row is highlighted, and the queue's size
/// are read from the screen with Windows' text reader, and a search is only started when they are right.
/// <paramref name="pictures"/> keeps pictures of the last few switches, for finding out what went wrong.
/// </summary>
internal sealed class MccMenu(Action<string> log, string pictures)
{
    private const string Game = "MCC-Win64-Shipping";
    private static readonly TimeSpan Hold = TimeSpan.FromMilliseconds(50), Gap = TimeSpan.FromMilliseconds(90); // MCC shows the result within the gap
    private static readonly TimeSpan FrontWait = TimeSpan.FromSeconds(3), FrontSettle = TimeSpan.FromMilliseconds(400);
    private const int KeptRuns = 5, Restore = 9;

    /// <summary>Returns null once the new search was started, or why it stopped.</summary>
    public async Task<string?> SwitchAsync(DualQueue.MenuPath path, Task searchStopped, CancellationToken stop)
    {
        using var game = FindGame();
        if (game is null) return "MCC's window was not found";
        if (Reader is null) return "Windows has no text reader for your language";
        // After a game the player may have gone to another window on purpose: the walk then waits until they come back to MCC.
        // The same after a game's scoreboard, where this is tried again while the screen shows: no pictures are made until MCC is in front.
        if (!path.AfterGame && !await BringToFrontAsync(game, stop)) return "MCC was not the window in front and could not be brought there";
        string folder = NewFolder();
        var screen = new Screen(this, game, folder, refocus: !path.AfterGame);
        var walk = new MccMenuWalk(screen, log);
        try { return await walk.RunAsync(path, searchStopped, stop); }
        finally
        {
            if (walk.Trail.Length > 0) log($"Read in the menus: {walk.Trail}."); // a cancel alone reads none
            await Task.WhenAll(screen.Saving);
            log($"Pictures of this switch: {folder}");
        }
    }

    /// <summary>
    /// Which of MCC's screens shows right now. Only looks: nothing is pressed and MCC is not brought to the front, so with another
    /// window over MCC the answer is Unknown. Never throws.
    /// </summary>
    public async Task<MenuPage> LookAsync()
    {
        try
        {
            using var game = FindGame();
            if (game is null || Reader is null || Copy(game.MainWindowHandle, PlaceArea) is not { } picture) return MenuPage.Unknown;
            return MenuPlace.PageOf(await TextAsync(picture, PlaceArea, Heading));
        }
        catch (Exception ex)
        {
            log($"MCC's screen could not be looked at: {ex.GetBaseException().Message}");
            return MenuPage.Unknown;
        }
    }

    private sealed class Screen(MccMenu menu, Process game, string folder, bool refocus) : IMenuScreen
    {
        private readonly Stopwatch _clock = Stopwatch.StartNew();
        public List<Task> Saving { get; } = [];

        public Task<bool> PressAsync(MenuKey key, CancellationToken stop) => menu.PressAsync(game, key, refocus, stop);
        public async Task<MenuPlace> ReadPlaceAsync() =>
            menu.Copy(game.MainWindowHandle, PlaceArea) is { } picture ? await MccMenu.ReadPlaceAsync(picture, PlaceArea) : new(MenuPage.Unknown, "");
        public async Task<MenuReading> ReadPresetAsync() =>
            menu.Copy(game.MainWindowHandle, MenuArea) is { } picture ? await MccMenu.ReadAsync(picture, MenuArea) : new("", null);
        public Task<MenuTicks> ReadTicksAsync() =>
            Task.FromResult(menu.Copy(game.MainWindowHandle, TickArea) is { } picture ? ReadTicks(picture, TickArea) : default);
        public async Task<MenuPopup> ReadPopupAsync() =>
            menu.Copy(game.MainWindowHandle, PopupArea) is { } picture ? await MccMenu.ReadPopupAsync(picture) : new(PopupKind.None);
        public async Task<bool> IsRosterOpenAsync() =>
            menu.Copy(game.MainWindowHandle, FooterArea) is { } picture && await MccMenu.IsRosterOpenAsync(picture);
        public void Picture(string step) =>
            Saving.Add(menu.SaveAsync(menu.Copy(game.MainWindowHandle, Everything), Path.Combine(folder, $"{Saving.Count + 1}-{step}-{_clock.ElapsedMilliseconds}ms.jpg")));
    }

    /// <summary>
    /// When MCC last wrote a report of a finished game (UTC), or null. Only the time of the file is read, not what is in it. MCC writes
    /// it the moment a game ends: multiplayer, Firefight ("survival") and campaign each have their own.
    /// </summary>
    public static DateTime? LastGameReport()
    {
        try
        {
            var folder = new DirectoryInfo(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "AppData", "LocalLow", "MCC", "Temporary"));
            if (!folder.Exists) return null;
            var times = folder.GetFiles("*carnagereport*.xml").Select(file => file.LastWriteTimeUtc).ToArray();
            return times.Length == 0 ? null : times.Max();
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.Security.SecurityException) { return null; }
    }

    private static Process? FindGame()
    {
        var games = Process.GetProcessesByName(Game);
        foreach (var other in games.Skip(1)) other.Dispose();
        return games.FirstOrDefault();
    }

    /// <summary>
    /// The player often looks at another window while searching, or goes to one during a switch. Done before the first press and again
    /// before any later press that finds MCC behind another window.
    /// </summary>
    private async Task<bool> BringToFrontAsync(Process game, CancellationToken stop)
    {
        if (InFront(game)) return true;
        var window = game.MainWindowHandle;
        if (window == IntPtr.Zero) return false;
        string behind = FrontName();
        var clock = Stopwatch.StartNew();
        for (int tries = 0; clock.Elapsed < FrontWait; tries++)
        {
            if (IsIconic(window)) ShowWindow(window, Restore);
            // Windows only lets a background program take the front while Alt is down (measured 2026-12-22 behind a browser: 0 of 7
            // without Alt, 8 of 8 with). Alt must not reach MCC: after it did, MCC's player list was open in 3 of 6 switches and
            // Escape did not close it. So the Toolbox takes the front for a window of its own, and hands it to MCC with no key down.
            // Only when that does not work twice is Alt held while MCC itself takes the front.
            bool own = tries < 2 && await ByWayOfToolboxAsync(window, stop);
            if (!own) TakeFront(window);
            await Task.Delay(100, stop);
            if (!InFront(game)) continue;
            await Task.Delay(FrontSettle, stop); // MCC has to draw and listen to the keyboard again
            if (!InFront(game)) continue; // another window took the front back: once more
            log($"Brought MCC to the front in {clock.Elapsed.TotalSeconds:0.0} s, {(own ? "by way of the Toolbox" : "with Alt held")} (it was behind {behind}; {PointerPlace(window)}).");
            return true;
        }
        log($"MCC could not be brought to the front in {FrontWait.TotalSeconds:0.#} s; in front now: {FrontName()}.");
        return false;
    }

    /// <summary>Takes the front for <paramref name="window"/> with Alt held. The window gets the release of Alt.</summary>
    private static void TakeFront(IntPtr window)
    {
        uint mine = GetCurrentThreadId(), theirs = GetWindowThreadProcessId(GetForegroundWindow(), out _);
        bool joined = theirs != 0 && theirs != mine && AttachThreadInput(mine, theirs, true);
        try
        {
            SendAlt(up: false);
            SetForegroundWindow(window);
        }
        finally
        {
            SendAlt(up: true); // never leave a key down
            if (joined) AttachThreadInput(mine, theirs, false);
        }
    }

    /// <summary>
    /// The front goes to an unseen window of the Toolbox first, which also gets the release of Alt. The program in front may hand the
    /// front to any window, so MCC then gets it without a key. False when the Toolbox did not get the front.
    /// </summary>
    private static async Task<bool> ByWayOfToolboxAsync(IntPtr window, CancellationToken stop)
    {
        if (Application.Current is not { } app) return false;
        Window? step = null;
        try
        {
            IntPtr own = app.Dispatcher.Invoke(() =>
            {
                step = new Window
                {
                    Width = 1, Height = 1, Left = -2000, Top = -2000, WindowStartupLocation = WindowStartupLocation.Manual,
                    WindowStyle = WindowStyle.None, ResizeMode = ResizeMode.NoResize, AllowsTransparency = true, Opacity = 0,
                    ShowInTaskbar = false, ShowActivated = false,
                };
                step.Show();
                return new WindowInteropHelper(step).Handle;
            });
            TakeFront(own);
            for (int waited = 0; waited < 10 && GetForegroundWindow() != own; waited++) await Task.Delay(15, stop);
            return GetForegroundWindow() == own && SetForegroundWindow(window);
        }
        finally
        {
            if (step is { } made) app.Dispatcher.Invoke(made.Close);
        }
    }

    /// <summary>The program whose window is in front, for the log.</summary>
    private static string FrontName()
    {
        try
        {
            GetWindowThreadProcessId(GetForegroundWindow(), out int front);
            if (front == 0) return "no window";
            using var process = Process.GetProcessById(front);
            return process.ProcessName;
        }
        catch (Exception ex) when (ex is ArgumentException or InvalidOperationException) { return "a window that closed"; }
    }

    /// <summary>Where the mouse pointer is over MCC, for the log: MCC may open its player list for a pointer resting on it.</summary>
    private static string PointerPlace(IntPtr window)
    {
        var corner = new Point();
        if (!GetCursorPos(out var pointer) || !GetClientRect(window, out var client) || !ClientToScreen(window, ref corner) || client.Right <= 0 || client.Bottom <= 0) return "pointer unknown";
        double across = (pointer.X - corner.X) * 100.0 / client.Right, down = (pointer.Y - corner.Y) * 100.0 / client.Bottom;
        return across is < 0 or > 100 || down is < 0 or > 100 ? "pointer outside MCC" : $"pointer {across:0} % across, {down:0} % down MCC";
    }

    private static void SendAlt(bool up)
    {
        Input[] input = [new Input { Type = 1, Key = new KeyInput { Virtual = 0x12, Flags = up ? 0x0002u : 0u } }];
        SendInput(1, input, Marshal.SizeOf<Input>());
    }

    private static bool InFront(Process game)
    {
        GetWindowThreadProcessId(GetForegroundWindow(), out int front);
        return front == game.Id;
    }

    private async Task<bool> PressAsync(Process game, MenuKey key, bool refocus, CancellationToken stop)
    {
        stop.ThrowIfCancellationRequested();
        if (!InFront(game) && !(refocus && await BringToFrontAsync(game, stop))) return false;
        bool sent = Send(key, up: false);
        await Task.Delay(Hold, CancellationToken.None); // never leave a key down
        sent &= Send(key, up: true);
        await Task.Delay(Gap, stop);
        return sent;
    }

    private static bool Send(MenuKey name, bool up)
    {
        // Scan codes; the arrows are "extended" keys.
        (ushort Scan, bool Extended) key = name switch
        {
            MenuKey.Escape => (0x01, false), MenuKey.Enter => (0x1C, false), MenuKey.Up => (0x48, true),
            MenuKey.Down => (0x50, true), MenuKey.Left => (0x4B, true), _ => (0x4D, true),
        };
        Input[] input = [new Input { Type = 1, Key = new KeyInput { Scan = key.Scan, Flags = 0x0008u | (key.Extended ? 0x0001u : 0u) | (up ? 0x0002u : 0u) } }];
        return SendInput(1, input, Marshal.SizeOf<Input>()) == 1;
    }

    // ── Reading the menu ─────────────────────────────────────────────────────

    // Parts of MCC's picture, as fractions of its width and height. The menu scales with the picture, which is always 16:9.
    private static readonly Rect16x9 Everything = new(0, 0, 1, 1), MenuArea = new(0.28, 0.385, 0.69, 0.58);
    internal static readonly Rect16x9 PresetText = new(0.29, 0.392, 0.42, 0.438), SizeText = new(0.29, 0.466, 0.42, 0.512), StatsText = new(0.48, 0.47, 0.685, 0.576);
    private static readonly Rect16x9 PlaceArea = new(0.04, 0.06, 0.34, 0.72), Heading = new(0.045, 0.072, 0.33, 0.125);
    internal readonly record struct Rect16x9(double Left, double Top, double Right, double Bottom);

    private static readonly OcrEngine? Reader = OcrEngine.TryCreateFromUserProfileLanguages();

    /// <param name="area">Which part of MCC's picture this is.</param>
    internal static async Task<MenuReading> ReadAsync(BitmapSource picture, Rect16x9 area) =>
        MenuReading.From(await TextAsync(picture, area, PresetText), await TextAsync(picture, area, SizeText), await TextAsync(picture, area, StatsText));

    internal static async Task<MenuPlace> ReadPlaceAsync(BitmapSource picture, Rect16x9 area)
    {
        var page = MenuPlace.PageOf(await TextAsync(picture, area, Heading));
        // After a game, Back from Social Games goes to the main menu (seen 2026-12-19), whose heading is the HALO logo.
        if (page == MenuPage.Unknown && HighlightAt(picture, area) is { } bar)
            return MenuPlace.MainFrom(await TextAsync(picture, area, new(0.054, bar - 0.024, 0.26, bar + 0.024))) ?? new(page, "");
        if (page == MenuPage.Unknown || HighlightAt(picture, area) is not { } middle ||
            page == MenuPage.Social && middle > 0.54) return new(page, ""); // the tiles start below the Social rows
        double left = page == MenuPage.Competitive ? 0.083 : 0.054; // past the rank icon
        return MenuPlace.From(page, await TextAsync(picture, area, new(left, middle - 0.024, 0.26, middle + 0.024)));
    }

    // The middle of the picture, below the Toolbox's own overlay.
    internal static readonly Rect16x9 PopupArea = new(0.22, 0.2, 0.78, 0.8), FooterArea = new(0.04, 0.9, 0.42, 0.96);

    internal static async Task<MenuPopup> ReadPopupAsync(BitmapSource picture)
    {
        var read = await RecognizeAsync(picture, PopupArea, PopupArea);
        if (MenuPopup.KindOf(read.Text) != PopupKind.BringParty) return MenuPopup.From(read.Text, []);
        var image = new FormatConvertedBitmap(picture, PixelFormats.Bgra32, null, 0);
        byte[] pixels = new byte[image.PixelWidth * image.PixelHeight * 4];
        image.CopyPixels(pixels, image.PixelWidth * 4, 0);
        // The reader sometimes skips short words that stand alone, but then finds them at another size.
        var buttons = ButtonsIn(read, TextWidth);
        foreach (double width in new[] { 2600.0, 2000.0, 4600.0 })
            if (buttons.Count < 2 || buttons.All(b => b.Name != "YES")) buttons = ButtonsIn(await RecognizeAsync(picture, PopupArea, PopupArea, width), width);
        return MenuPopup.From(read.Text, buttons);

        List<MenuPopup.Button> ButtonsIn(OcrResult result, double textWidth)
        {
            double scale = (PopupArea.Right - PopupArea.Left) * textWidth / image.PixelWidth;
            var found = new List<MenuPopup.Button>();
            foreach (var line in result.Lines)
            {
                // A button's word stands alone on its line, or beside the other buttons.
                string[] names = [.. line.Words.Select(w => MenuReading.Letters(w.Text))];
                if (names.Any(n => n is not ("YES" or "NO" or "CANCEL"))) continue;
                foreach (var (word, name) in line.Words.Zip(names))
                {
                    var box = word.BoundingRect;
                    double left = box.X / scale, right = (box.X + box.Width) / scale, middle = (left + right) / 2, y = (box.Y + box.Height / 2) / scale, high = box.Height / scale;
                    // Only beside the word: longer words would look brighter.
                    found.Add(new(name, middle, y, (Light(middle - 6.5 * high, y - high, left - 0.4 * high, y + high) + Light(right + 0.4 * high, y - high, middle + 6.5 * high, y + high)) / 2));
                }
            }
            return found;
        }

        double Light(double left, double top, double right, double bottom)
        {
            long sum = 0, count = 0;
            for (int y = Math.Max(0, (int)top); y < Math.Min(image.PixelHeight, bottom); y++)
                for (int x = Math.Max(0, (int)left); x < Math.Min(image.PixelWidth, right); x++, count++)
                    sum += pixels[(y * image.PixelWidth + x) * 4] + pixels[(y * image.PixelWidth + x) * 4 + 1] + pixels[(y * image.PixelWidth + x) * 4 + 2];
            return count == 0 ? 0 : sum / 3.0 / count;
        }
    }

    /// <summary>
    /// While the player list is open, the bottom row only has Options &amp; Career, standing where Back normally does (seen on 2026-12-16).
    /// The reader often skips words on this row, so a missing Back says nothing: on 2026-12-20 that made the Toolbox press Escape on
    /// Social Games and leave it. Where Options stands is what counts: at 6.6 % of the width with the list open, 12 % or more otherwise.
    /// </summary>
    internal static async Task<bool> IsRosterOpenAsync(BitmapSource picture)
    {
        var read = await RecognizeAsync(picture, FooterArea, FooterArea);
        if (MenuReading.Letters(read.Text).Contains("BACK")) return false;
        return read.Lines.SelectMany(line => line.Words).Any(word =>
            MenuReading.Letters(word.Text) == "OPTIONS" && FooterArea.Left + word.BoundingRect.X / TextWidth < RosterOptionsLeft);
    }

    private const double RosterOptionsLeft = 0.1;

    private static readonly Rect16x9 TickArea = new(0.04, 0.6, 0.7, 0.84);

    /// <summary>Finds the white tick squares on the two rows of tiles, games above and game categories below.</summary>
    internal static MenuTicks ReadTicks(BitmapSource picture, Rect16x9 area)
    {
        double width = picture.PixelWidth / (area.Right - area.Left), height = picture.PixelHeight / (area.Bottom - area.Top);
        var image = new FormatConvertedBitmap(picture, PixelFormats.Bgra32, null, 0);
        byte[] pixels = new byte[image.PixelWidth * image.PixelHeight * 4];
        image.CopyPixels(pixels, image.PixelWidth * 4, 0);
        int Darkest(double x, double y)
        {
            int i = ((int)((y - area.Top) * height) * image.PixelWidth + (int)((x - area.Left) * width)) * 4;
            return Math.Min(pixels[i], Math.Min(pixels[i + 1], pixels[i + 2]));
        }
        int Row(double y) => Enumerable.Range(0, 9).Sum(tile =>
        {
            double x = 0.0601 + tile * 0.07115;
            // White in the middle and all around it, with a dark ring between the square and its frame.
            bool white = new[] { (0.0, 0.0), (-0.0022, 0.0), (0.0022, 0.0), (0.0, -0.0035), (0.0, 0.0035) }.All(d => Darkest(x + d.Item1, y + d.Item2) > 190);
            bool ring = new[] { (-0.0048, 0.0), (0.0048, 0.0), (0.0, -0.0085), (0.0, 0.0085) }.Count(d => Darkest(x + d.Item1, y + d.Item2) < 150) >= 3;
            return white && ring ? 1 << tile : 0;
        });
        return new(Row(0.649), Row(0.802));
    }

    // The highlighted row has a thin cyan bar at its left edge, as tall as the row. Returns the middle of that row.
    private static double? HighlightAt(BitmapSource picture, Rect16x9 area)
    {
        double width = picture.PixelWidth / (area.Right - area.Left), height = picture.PixelHeight / (area.Bottom - area.Top);
        int left = (int)((0.0465 - area.Left) * width), wide = (int)(0.005 * width), top = (int)((0.2 - area.Top) * height), high = (int)(0.5 * height);
        var strip = new FormatConvertedBitmap(new CroppedBitmap(picture, new Int32Rect(left, top, wide, high)), PixelFormats.Bgra32, null, 0);
        byte[] pixels = new byte[wide * high * 4];
        strip.CopyPixels(pixels, wide * 4, 0);
        for (int x = 0; x < wide; x++)
            for (int y = 0, run = 0; y <= high; y++)
            {
                int i = (y * wide + x) * 4;
                if (y < high && pixels[i] > 200 && pixels[i + 1] > 195 && pixels[i + 1] - pixels[i + 2] > 45) { run++; continue; } // green well above red: cyan, not white or blue
                if (run / height is > 0.035 and < 0.07) return 0.2 + (y - run / 2.0) / height;
                run = 0;
            }
        return null;
    }

    private const double TextWidth = 3600; // how wide MCC's whole picture would be at the size the reader gets: it needs large letters

    private static async Task<string> TextAsync(BitmapSource picture, Rect16x9 area, Rect16x9 part) => (await RecognizeAsync(picture, area, part)).Text;

    private static async Task<OcrResult> RecognizeAsync(BitmapSource picture, Rect16x9 area, Rect16x9 part, double textWidth = TextWidth)
    {
        double width = picture.PixelWidth / (area.Right - area.Left), height = picture.PixelHeight / (area.Bottom - area.Top);
        var crop = new CroppedBitmap(picture, new Int32Rect((int)((part.Left - area.Left) * width), (int)((part.Top - area.Top) * height),
            (int)((part.Right - part.Left) * width), (int)((part.Bottom - part.Top) * height)));
        double scale = textWidth / width;
        var large = new FormatConvertedBitmap(new TransformedBitmap(crop, new ScaleTransform(scale, scale)), PixelFormats.Bgra32, null, 0);
        byte[] pixels = new byte[large.PixelWidth * large.PixelHeight * 4];
        large.CopyPixels(pixels, large.PixelWidth * 4, 0);
        using var bitmap = SoftwareBitmap.CreateCopyFromBuffer(pixels.AsBuffer(), BitmapPixelFormat.Bgra8, large.PixelWidth, large.PixelHeight, BitmapAlphaMode.Ignore);
        return await Reader!.RecognizeAsync(bitmap);
    }

    // ── Pictures ─────────────────────────────────────────────────────────────

    private string NewFolder()
    {
        string folder = Path.Combine(pictures, DateTime.Now.ToString("yyyyMMdd-HHmmss"));
        try
        {
            Directory.CreateDirectory(folder);
            foreach (string old in Directory.GetDirectories(pictures).OrderDescending().Skip(KeptRuns)) Directory.Delete(old, true);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { log($"Menu pictures: {ex.Message}"); }
        return folder;
    }

    // Copies a part of MCC's picture from the screen.
    private BitmapSource? Copy(IntPtr window, Rect16x9 part)
    {
        IntPtr screen = GetDC(IntPtr.Zero), memory = IntPtr.Zero, bitmap = IntPtr.Zero;
        try
        {
            var corner = new Point();
            if (!GetClientRect(window, out var client) || !ClientToScreen(window, ref corner) || client.Right <= 0 || client.Bottom <= 0) return null;
            // On a wider or taller window the menu keeps its 16:9 shape in the middle.
            double wide = Math.Min(client.Right, client.Bottom * 16 / 9.0), high = wide * 9 / 16;
            int left = corner.X + (int)((client.Right - wide) / 2 + part.Left * wide), top = corner.Y + (int)((client.Bottom - high) / 2 + part.Top * high);
            int width = (int)((part.Right - part.Left) * wide), height = (int)((part.Bottom - part.Top) * high);
            memory = CreateCompatibleDC(screen);
            bitmap = CreateCompatibleBitmap(screen, width, height);
            IntPtr before = SelectObject(memory, bitmap);
            bool copied = BitBlt(memory, 0, 0, width, height, screen, left, top, 0x00CC0020);
            SelectObject(memory, before);
            if (!copied) return null;
            var picture = Imaging.CreateBitmapSourceFromHBitmap(bitmap, IntPtr.Zero, Int32Rect.Empty, BitmapSizeOptions.FromEmptyOptions());
            picture.Freeze();
            return picture;
        }
        catch (Exception ex)
        {
            log($"Menu picture: {ex.Message}");
            return null;
        }
        finally
        {
            if (bitmap != IntPtr.Zero) DeleteObject(bitmap);
            if (memory != IntPtr.Zero) DeleteDC(memory);
            ReleaseDC(IntPtr.Zero, screen);
        }
    }

    private Task SaveAsync(BitmapSource? picture, string file) => picture is null ? Task.CompletedTask : Task.Run(() =>
    {
        try
        {
            double scale = Math.Min(1, 1280.0 / picture.PixelWidth);
            var encoder = new JpegBitmapEncoder { QualityLevel = 80 };
            encoder.Frames.Add(BitmapFrame.Create(new TransformedBitmap(picture, new ScaleTransform(scale, scale))));
            using var output = File.Create(file);
            encoder.Save(output);
        }
        catch (Exception ex) { log($"Menu picture: {ex.Message}"); }
    });

    [StructLayout(LayoutKind.Sequential)] private struct Point { public int X, Y; }
    [StructLayout(LayoutKind.Sequential)] private struct Rect { public int Left, Top, Right, Bottom; }
    [StructLayout(LayoutKind.Sequential)] private struct KeyInput { public ushort Virtual, Scan; public uint Flags, Time; public IntPtr Extra; }
    [StructLayout(LayoutKind.Sequential)] private struct Input { public uint Type; public KeyInput Key; private readonly ulong _unionPadding; } // the union is as big as MOUSEINPUT

    [DllImport("user32.dll", SetLastError = true)] private static extern uint SendInput(uint count, Input[] inputs, int size);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out int process);
    [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr window);
    [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr window);
    [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr window, int command);
    [DllImport("user32.dll")] private static extern bool AttachThreadInput(uint thread, uint to, bool attach);
    [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] private static extern bool GetClientRect(IntPtr window, out Rect rect);
    [DllImport("user32.dll")] private static extern bool ClientToScreen(IntPtr window, ref Point point);
    [DllImport("user32.dll")] private static extern bool GetCursorPos(out Point point);
    [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr window);
    [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr window, IntPtr dc);
    [DllImport("gdi32.dll")] private static extern IntPtr CreateCompatibleDC(IntPtr dc);
    [DllImport("gdi32.dll")] private static extern IntPtr CreateCompatibleBitmap(IntPtr dc, int width, int height);
    [DllImport("gdi32.dll")] private static extern IntPtr SelectObject(IntPtr dc, IntPtr item);
    [DllImport("gdi32.dll")] private static extern bool BitBlt(IntPtr to, int x, int y, int width, int height, IntPtr from, int fromX, int fromY, uint operation);
    [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr item);
    [DllImport("gdi32.dll")] private static extern bool DeleteDC(IntPtr dc);
}
