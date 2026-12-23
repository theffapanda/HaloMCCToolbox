using System.IO;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;

namespace HaloToolbox;

/// <summary>The Multi Queue tab: which queues the Toolbox searches beside MCC, and which games and modes in each.</summary>
public partial class MultiQueueView : UserControl
{
    private sealed record Row(CheckBox Tick, TextBlock Name, TextBlock Detail, RadioButton? Pick);

    /// <summary>One section of queues and, unless it is ranked, the modes of the queue picked in it.</summary>
    private sealed class Section(string key)
    {
        public string Key { get; } = key;
        public bool HasModes => Key != MultiQueueOptions.Ranked;
        public bool HasPresets => Key != MultiQueueOptions.Firefight; // two queues are ticked faster than a preset is found
        public required CheckBox On;
        public required ToggleButton Header;
        public required TextBlock Title, Count;
        public required Panel Body;
        public required UniformGrid List;
        public TextBlock? ModeTitle, ModeNote;
        public Action? ShowPreset, ShowModePreset; // bring the preset's name up to date
        public Grid? Modes;
        public DualQueue.SocialQueue? Shown;
        public IReadOnlyList<string> Options = [];
        public HashSet<string> Chosen = [];
    }

    private readonly DualQueue _queue;
    private readonly Func<int> _party;
    private readonly Func<bool> _proxyReady;
    private readonly Func<Task> _startProxy;
    private bool _startingProxy;
    private readonly string _optionsFile;
    private readonly MultiQueueOptions _options;
    private readonly List<Section> _sections = [];
    private readonly Dictionary<DualQueue.SocialQueue, Row> _rows = [];
    private string? _saveProblem;
    private DateTimeOffset _matchesCheckedAt;

    internal MultiQueueView(DualQueue queue, Func<int> party, Func<bool> proxyReady, Func<Task> startProxy, string optionsFile, string oldSelectionFile)
    {
        (_queue, _party, _proxyReady, _startProxy, _optionsFile) = (queue, party, proxyReady, startProxy, optionsFile);
        InitializeComponent();
        _options = Load(optionsFile, oldSelectionFile);
        foreach (string key in MultiQueueOptions.Sections) AddSection(key);
        Apply();
        ShowSound();
        _soundSettled.Tick += (_, _) => SoundSettled();
        IsVisibleChanged += (_, _) => Refresh();
        ShowAll();
    }

    private static MultiQueueOptions Load(string optionsFile, string oldSelectionFile)
    {
        try
        {
            if (File.Exists(optionsFile)) return new(File.ReadAllText(optionsFile));
            if (File.Exists(oldSelectionFile)) return new(null, File.ReadAllLines(oldSelectionFile));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        return new();
    }

    // ── Sections ─────────────────────────────────────────────────────────────

    private void AddSection(string key)
    {
        string name = key.ToUpperInvariant();
        var on = new CheckBox { Content = name, FontSize = 14, FontWeight = FontWeights.Bold, Margin = new Thickness(18, 0, 18, 0), ToolTip = "Untick to leave this section out of your searches. Your ticks are kept." };
        on.SetResourceReference(StyleProperty, "MapCheckBox");
        AutomationProperties.SetName(on, $"Search {key} queues");
        SectionSwitches.Children.Add(on);

        var count = Label("", 12, "MutedBrush");
        DockPanel.SetDock(count, Dock.Right);
        count.VerticalAlignment = VerticalAlignment.Center;
        var title = Label(name, 17, "TextBrush", bold: true);
        var header = new ToggleButton { Style = (Style)Resources["SectionHeader"], Content = new DockPanel { Children = { count, title } } };
        AutomationProperties.SetName(header, $"Show {key} queues");
        var body = new StackPanel();
        var list = new UniformGrid { Columns = 2, Margin = new Thickness(0, 4, 0, 4) };
        var section = new Section(key) { On = on, Header = header, Title = title, Count = count, Body = body, List = list };
        _sections.Add(section);

        on.Click += (_, _) => Change(() => _options.SetOn(key, on.IsChecked == true));
        header.Click += (_, _) => Change(() => _options.SetOpen(key, header.IsChecked == true));

        // A playlist MCC has not shown the Toolbox yet goes last.
        var queues = DualQueue.All.Where(q => MultiQueueOptions.SectionOf(q) == key).OrderBy(q => q.Ranked && _queue.LearnedModes(q, 1) is null).ToList();
        if (section.HasPresets) body.Children.Add(AllOrNone($"{key} queues", all => TickAll(queues, all), new Thickness(0, 10, 14, 0)));
        body.Children.Add(list);
        foreach (var queue in queues) AddRow(section, queue);
        if (key == MultiQueueOptions.Ranked)
        {
            var note = Label("The whole playlist is searched, with the rank MCC last sent. If you do not switch in time, the seat is given back, and MCC may count that as quitting and ban you from matchmaking for a while.", 12, "MutedBrush");
            (note.TextWrapping, note.Margin) = (TextWrapping.Wrap, new Thickness(14, 4, 14, 8));
            body.Children.Add(note);
        }
        if (section.HasPresets) body.Children.Add(Presets(key, () => key, new Thickness(0, 0, 14, 12), out section.ShowPreset));
        if (section.HasModes) AddModes(section, queues);

        var frame = new Border { BorderThickness = new Thickness(1), Margin = new Thickness(0, 0, 0, 12), Child = new StackPanel { Children = { header, body } } };
        frame.SetResourceReference(Border.BorderBrushProperty, "BorderBrush");
        SectionList.Children.Add(frame);
    }

    private void AddModes(Section section, List<DualQueue.SocialQueue> queues)
    {
        section.Shown = queues.FirstOrDefault(q => _options.Ticked(section.Key).Contains(q.Key)) ?? queues[0];
        _rows[section.Shown].Pick!.IsChecked = true;
        section.ModeTitle = Label("", 17, "TextBrush", bold: true);
        section.ModeNote = Label("", 12, "MutedBrush");
        (section.ModeNote.TextWrapping, section.ModeNote.Margin) = (TextWrapping.Wrap, new Thickness(0, 4, 0, 8));
        section.Modes = new Grid();
        var buttons = AllOrNone($"{section.Key} modes", all => SetModes(section, section.Options, all), default);
        DockPanel.SetDock(buttons, Dock.Right);
        var panel = new StackPanel { Children = { new DockPanel { Children = { buttons, section.ModeTitle } }, section.ModeNote, section.Modes } };
        if (section.HasPresets)
        {
            panel.MinHeight = 400; // tall enough for the biggest queue, so the page does not jump when another is picked
            panel.Children.Add(Presets($"{section.Key} modes", () => section.Shown.Key, new Thickness(0, 10, 0, 0), out section.ShowModePreset));
        }
        var frame = new Border { BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(14, 12, 14, 12), Child = panel };
        frame.SetResourceReference(Border.BorderBrushProperty, "BorderBrush");
        section.Body.Children.Add(frame);
    }

    private static TextBlock Label(string text, double size, string brush, bool bold = false)
    {
        var label = new TextBlock { Text = text, FontSize = size, FontWeight = bold ? FontWeights.Bold : FontWeights.Normal };
        label.SetResourceReference(TextBlock.ForegroundProperty, brush);
        return label;
    }

    private static Button SmallButton(string text, string name, Action click, Thickness margin = default)
    {
        var button = new Button { Content = text, Padding = new Thickness(14, 5, 14, 5), Margin = margin };
        button.SetResourceReference(StyleProperty, "PrimaryButton");
        AutomationProperties.SetName(button, name);
        button.Click += (_, _) => click();
        return button;
    }

    private static StackPanel AllOrNone(string what, Action<bool> set, Thickness margin) => new()
    {
        Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = margin,
        Children = { SmallButton("ALL", $"Tick all {what}", () => set(true)), SmallButton("NONE", $"Untick all {what}", () => set(false), new Thickness(8, 0, 0, 0)) },
    };

    /// <param name="key">The section or queue whose presets these are.</param>
    private StackPanel Presets(string what, Func<string> key, Thickness margin, out Action show)
    {
        var label = Label("", 12, "AccentBrush", bold: true);
        (label.TextAlignment, label.TextTrimming) = (TextAlignment.Center, TextTrimming.CharacterEllipsis);
        var name = new Button { Style = (Style)Resources["HeadingButton"], Content = label, Width = 188, Padding = new Thickness(6, 5, 6, 5), ToolTip = "Click to rename" };
        AutomationProperties.SetName(name, $"Rename preset of {what}");
        var box = new TextBox { MaxLength = MultiQueueOptions.MaxName, Width = 188, FontSize = 12, VerticalAlignment = VerticalAlignment.Center, VerticalContentAlignment = VerticalAlignment.Center, Visibility = Visibility.Collapsed };
        box.SetResourceReference(StyleProperty, "DarkTextBox");
        AutomationProperties.SetName(box, $"New name for preset of {what}");
        string editing = "";
        bool sure = false;

        void Edit()
        {
            (editing, box.Text) = (key(), _options.NameOf(key()));
            (name.Visibility, box.Visibility) = (Visibility.Collapsed, Visibility.Visible);
            box.UpdateLayout(); // a box that was just shown cannot take the keyboard yet
            box.Focus();
            box.SelectAll();
        }
        void Done(bool keep)
        {
            if (box.Visibility != Visibility.Visible) return;
            (name.Visibility, box.Visibility) = (Visibility.Visible, Visibility.Collapsed);
            if (keep) _options.Rename(editing, box.Text);
            Save(); // nothing else is redrawn: the click that ended this may be on its way to a box
            label.Text = $"{_options.NameOf(key())} ✎";
        }
        name.Click += (_, _) => Edit();
        box.LostKeyboardFocus += (_, _) => Done(true);
        box.KeyDown += (_, e) =>
        {
            if (e.Key is not (System.Windows.Input.Key.Enter or System.Windows.Input.Key.Escape)) return;
            e.Handled = true;
            Done(e.Key == System.Windows.Input.Key.Enter);
            name.Focus();
        };

        var add = SmallButton("SAVE AS NEW", $"Save as new preset of {what}", () =>
        {
            if (!_options.Add(key())) return;
            // Modes that still follow MCC are fixed now: saving means keeping what is shown.
            if (DualQueue.All.FirstOrDefault(q => q.Key == key() && !q.Ranked) is { } queue) _options.SetModes(queue, Chosen(queue));
            Change(() => { });
            Edit();
        }, new Thickness(0, 0, 8, 0));
        var delete = SmallButton("DELETE", $"Delete preset of {what}", () => { }, new Thickness(0, 0, 8, 0));
        delete.Click += (_, _) =>
        {
            if (sure) Change(() => _options.Remove(key()));
            else (sure, delete.Content) = (true, "SURE?");
        };
        // Going anywhere else takes the question back.
        delete.LostKeyboardFocus += (_, _) => (sure, delete.Content) = (false, "DELETE");
        delete.MouseLeave += (_, _) => (sure, delete.Content) = (false, "DELETE");

        show = () =>
        {
            label.Text = $"{_options.NameOf(key())} ✎";
            (sure, delete.Content) = (false, "DELETE");
            int count = _options.Count(key());
            delete.IsEnabled = count > 1;
            add.IsEnabled = count < MultiQueueOptions.MaxPresets;
            add.ToolTip = "Saves these ticks as a new preset, for you to name.";
        };
        return new()
        {
            Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = margin,
            Children =
            {
                delete, add,
                SmallButton("<", $"Previous preset of {what}", () => Change(() => _options.Turn(key(), -1))), name, box,
                SmallButton(">", $"Next preset of {what}", () => Change(() => _options.Turn(key(), 1))),
            },
        };
    }

    private void Change(Action change)
    {
        change();
        Save();
        ShowAll();
    }

    // ── Queue list ───────────────────────────────────────────────────────────

    private void AddRow(Section section, DualQueue.SocialQueue queue)
    {
        var name = Label(queue.Ranked ? queue.Name["Ranked ".Length..] : queue.Name, 14, "TextBrush", bold: true); // the section says it is ranked
        var detail = Label("", 11, "MutedBrush");
        detail.Margin = new Thickness(0, 2, 0, 0);
        var text = new StackPanel { Children = { name, detail } };

        var tick = new CheckBox { Margin = new Thickness(14, 0, 0, 0), VerticalAlignment = VerticalAlignment.Center };
        tick.SetResourceReference(StyleProperty, "MapCheckBox");
        ToolTipService.SetShowOnDisabled(tick, true);
        AutomationProperties.SetName(tick, $"Search {queue.Name}");
        var row = new DockPanel();
        DockPanel.SetDock(tick, Dock.Left);
        row.Children.Add(tick);
        RadioButton? pick = null;
        if (section.HasModes)
        {
            pick = new RadioButton { GroupName = $"MultiQueue-{section.Key}", Content = text, Style = (Style)Resources["QueueRow"] };
            AutomationProperties.SetName(pick, $"Show {queue.Name} modes");
            pick.Checked += (_, _) =>
            {
                if (section.Shown == queue) return;
                section.Shown = queue;
                if (section.Modes is not null) Show(section);
            };
            row.Children.Add(pick);
        }
        else
        {
            // Nothing to pick inside a ranked playlist, so its name ticks it too.
            (tick.Content, tick.Margin, text.Margin) = (text, new Thickness(14, 7, 0, 7), new Thickness(4, 0, 0, 0));
        }
        tick.Click += (_, _) =>
        {
            if (pick is not null) pick.IsChecked = true;
            Change(() => Tick(queue, tick.IsChecked == true));
        };
        section.List.Children.Add(row);
        _rows[queue] = new Row(tick, name, detail, pick);
    }

    private void Tick(DualQueue.SocialQueue queue, bool on)
    {
        _options.Tick(queue, on);
        if (on && !queue.Ranked && Chosen(queue).Count == 0) _options.SetModes(queue, _queue.Options(queue)); // a queue without modes would do nothing
    }

    private void TickAll(List<DualQueue.SocialQueue> queues, bool on) => Change(() =>
    {
        foreach (var queue in queues) Tick(queue, on);
    });

    // Until the player changes a queue here, it uses what they last searched in MCC.
    private HashSet<string> Chosen(DualQueue.SocialQueue queue) =>
        [.. _options.Modes(queue) ?? (IEnumerable<string>?)_queue.LearnedModes(queue, Math.Max(1, _party())) ?? _queue.Options(queue)];

    // ── Games and modes ──────────────────────────────────────────────────────

    private void ShowAll()
    {
        foreach (var (queue, row) in _rows) row.Tick.IsChecked = _options.Ticked(MultiQueueOptions.SectionOf(queue)).Contains(queue.Key);
        foreach (var section in _sections)
        {
            bool on = _options.IsOn(section.Key), open = _options.IsOpen(section.Key);
            section.On.IsChecked = on;
            section.Header.IsChecked = open;
            section.Header.SetResourceReference(BackgroundProperty, on ? "ComboSelectedBrush" : "PanelBrush");
            section.Title.Opacity = on ? 1 : 0.5;
            section.Body.Visibility = open ? Visibility.Visible : Visibility.Collapsed;
            section.Body.Opacity = on ? 1 : 0.45;
            section.ShowPreset?.Invoke();
            if (section.HasModes) Show(section);
        }
        Refresh();
    }

    /// <summary>Draws the modes of the queue picked in a section.</summary>
    private void Show(Section section)
    {
        var (queue, grid) = (section.Shown!, section.Modes!);
        section.Options = _queue.Options(queue);
        section.Chosen = Chosen(queue);
        section.ModeTitle!.Text = queue.Name;
        section.ShowModePreset?.Invoke();
        grid.Children.Clear();
        grid.RowDefinitions.Clear();
        grid.ColumnDefinitions.Clear();

        var options = section.Options.Select(o => o.Split('_', 2)).Where(o => o.Length == 2).ToList();
        var games = DualQueue.Games.Select(g => g.Id).Where(id => options.Any(o => o[0] == id)).ToList();
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(120) });
        grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        foreach (string game in games)
        {
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            AddHeading(section, game == "Halo2A" ? "Halo 2 Anniv." : DualQueue.GameName(game), 0, grid.ColumnDefinitions.Count - 1, section.Options.Where(o => o.StartsWith(game + "_", StringComparison.Ordinal)));
        }
        foreach (string tag in options.Select(o => o[1]).Distinct())
        {
            grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto, MinHeight = 36 });
            int row = grid.RowDefinitions.Count - 1;
            var line = new Border { BorderThickness = new Thickness(0, 1, 0, 0), IsHitTestVisible = false };
            line.SetResourceReference(Border.BorderBrushProperty, "SubtleBrush");
            Grid.SetColumnSpan(line, games.Count + 1);
            Place(grid, line, row, 0);
            AddHeading(section, DualQueue.ModeName(tag), row, 0, section.Options.Where(o => o.Split('_', 2)[^1] == tag));
            for (int i = 0; i < games.Count; i++)
            {
                string mode = $"{games[i]}_{tag}";
                if (!section.Options.Contains(mode)) continue;
                var box = new CheckBox { IsChecked = section.Chosen.Contains(mode), HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(10, 0, 0, 0) };
                box.SetResourceReference(StyleProperty, "MapCheckBox");
                box.ToolTip = $"{DualQueue.GameName(games[i])}: {DualQueue.ModeName(tag)}";
                AutomationProperties.SetName(box, (string)box.ToolTip);
                box.Click += (_, _) => SetModes(section, [mode], box.IsChecked == true, redraw: false); // keeps the keyboard where it is
                Place(grid, box, row, i + 1);
            }
        }
        Refresh();
    }

    private void AddHeading(Section section, string text, int row, int column, IEnumerable<string> modes)
    {
        bool top = row == 0;
        var heading = new Button
        {
            Style = (Style)Resources["HeadingButton"], Padding = new Thickness(0, 4, 0, 4),
            HorizontalContentAlignment = top ? HorizontalAlignment.Center : HorizontalAlignment.Left,
            Content = new TextBlock { Text = text, TextWrapping = TextWrapping.Wrap, TextAlignment = top ? TextAlignment.Center : TextAlignment.Left },
            VerticalAlignment = top ? VerticalAlignment.Bottom : VerticalAlignment.Center,
        };
        AutomationProperties.SetName(heading, $"Tick or untick all {text}");
        string[] all = [.. modes];
        heading.Click += (_, _) => SetModes(section, all, !all.All(Chosen(section.Shown!).Contains));
        Place(section.Modes!, heading, row, column);
    }

    private static void Place(Grid grid, UIElement element, int row, int column)
    {
        Grid.SetRow(element, row);
        Grid.SetColumn(element, column);
        grid.Children.Add(element);
    }

    private void SetModes(Section section, IEnumerable<string> modes, bool on, bool redraw = true)
    {
        var chosen = Chosen(section.Shown!);
        if (on) chosen.UnionWith(modes); else chosen.ExceptWith(modes);
        _options.SetModes(section.Shown!, chosen);
        section.Chosen = chosen;
        Save();
        if (redraw) Show(section);
    }

    // ── Saving and status ────────────────────────────────────────────────────

    private void Apply() => _queue.Select(_options.InUse, _options.ModesInUse);

    private void Save()
    {
        Apply();
        Write();
        Refresh();
    }

    private void Write()
    {
        try
        {
            // Written beside the old file first, so a crash never leaves half a file.
            File.WriteAllText(_optionsFile + ".new", _options.ToJson());
            File.Move(_optionsFile + ".new", _optionsFile, true);
            _saveProblem = null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { _saveProblem = $"Your choices could not be saved: {ex.Message}"; }
    }

    // â”€â”€ Match found sound â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

    private static readonly object SoundLock = new();
    private readonly System.Windows.Threading.DispatcherTimer _soundSettled = new() { Interval = TimeSpan.FromMilliseconds(350) };
    private bool _showingSound;

    /// <summary>The sound for a match that needs a switch, at the player's volume. Returns when it has played. Not for the UI thread.</summary>
    internal void PlayMatchSound() => Play(_options.SoundLevel, wait: true);

    /// <param name="wait">False drops the sound when one is still playing, so tries do not pile up.</param>
    private static void Play(int volume, bool wait)
    {
        if (volume <= 0) return;
        bool mine = false;
        try
        {
            if (wait) Monitor.Enter(SoundLock, ref mine); else Monitor.TryEnter(SoundLock, ref mine);
            if (!mine) return;
            using var player = new System.Media.SoundPlayer(new MemoryStream(MatchSound.Wav(volume)));
            player.PlaySync();
        }
        catch (Exception ex) when (ex is InvalidOperationException or IOException or TimeoutException) { } // no way to play it: the overlay still shows the match
        finally { if (mine) Monitor.Exit(SoundLock); }
    }

    private void ShowSound()
    {
        _showingSound = true;
        SoundBox.IsChecked = !_options.Muted;
        SoundSlider.Value = _options.Volume;
        _showingSound = false;
        SoundSlider.Visibility = _options.Muted ? Visibility.Collapsed : Visibility.Visible;
        SoundBox.Content = _options.Muted ? "\uE74F" : "\uE767"; // speaker, crossed out or not
        SoundBox.ToolTip = _options.Muted ? "Match found sound: muted. Click to turn it on." : "Match found sound: on. Click to mute.";
        SoundSlider.ToolTip = $"Match found sound volume: {_options.Volume}%";
    }

    private void Sound_Click(object sender, RoutedEventArgs e)
    {
        _options.Muted = SoundBox.IsChecked != true;
        ShowSound();
        Write();
        Refresh();
        TestSound(); // turning it on lets you hear it
    }

    // Saved and played once the slider rests, not at every step of a drag.
    private void SoundSlider_ValueChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
    {
        if (_showingSound) return;
        _options.Volume = (int)Math.Round(e.NewValue);
        ShowSound();
        _soundSettled.Stop();
        _soundSettled.Start();
    }

    private void SoundSettled()
    {
        _soundSettled.Stop();
        Write();
        Refresh();
        TestSound();
    }


    private void TestSound()
    {
        int volume = _options.SoundLevel;
        Task.Run(() => Play(volume, wait: false));
    }

    /// <summary>On while Multi Queue is on and searches without MCC whenever it sits at its menu.</summary>
    public bool QueueOn => _queue.Enabled && _queue.IdleAuto;

    /// <summary>
    /// QUEUE, on the tab or the overlay: turns Multi Queue on and searches without MCC whenever it sits at its menu (a search started in MCC
    /// still gets the other queues beside it), or turns all of that off. Not saved: it changes live matchmaking, so it starts off every time.
    /// With the proxy off it starts the proxy first, the way START PROXY does (the Toolbox may relaunch as Administrator), then turns on.
    /// </summary>
    public async void ToggleQueue()
    {
        if (_startingProxy) return;
        if (!QueueOn && !_proxyReady())
        {
            _startingProxy = true;
            try { await _startProxy(); }
            finally { _startingProxy = false; }
        }
        if (!QueueOn && !_proxyReady())
        {
            StatusText.Text = "Start the MCC data proxy on the Home tab first.";
            _keepMessage = true;
            Refresh();
            return;
        }
        _keepMessage = false;
        if (QueueOn)
        {
            _queue.IdleAuto = false;
            _queue.SetEnabled(false);
        }
        else
        {
            _queue.SetEnabled(true);
            _queue.IdleAuto = true;
        }
        Refresh();
    }

    private void IdleToggle_Click(object sender, RoutedEventArgs e) => ToggleQueue();

    // Not saved: it is an experiment, so it starts off every time.
    private void AutoSwitch_Click(object sender, RoutedEventArgs e) => _queue.AutoSwitch = AutoSwitchBox.IsChecked == true;

    public bool AutoSwitchOn => _queue.AutoSwitch;

    /// <summary>Auto-switch from the overlay: the same setting as the tick on the tab, changed without leaving MCC.</summary>
    public void ToggleAutoSwitch()
    {
        _queue.AutoSwitch = !_queue.AutoSwitch;
        Refresh();
    }

    private DateTime _helpClosedAt;

    private void Help_Closed(object? sender, EventArgs e) => _helpClosedAt = DateTime.UtcNow;

    // Pressing the button while the help is open already closes it, so that same click must not open it again.
    private void Help_Click(object sender, RoutedEventArgs e) => HelpPopup.IsOpen = DateTime.UtcNow - _helpClosedAt > TimeSpan.FromMilliseconds(300);

    private string ReadyText()
    {
        int count = _options.InUse.Count();
        return count == 0 ? "Nothing to search.\nTurn on a section and tick a queue."
            : $"{count} {(count == 1 ? "queue" : "queues")} ticked.\nPress QUEUE to search them while MCC waits at its menu.";
    }

    private bool _keepMessage;

    /// <summary>Called every second and whenever the searches change.</summary>
    public void Refresh()
    {
        IdleToggle.IsChecked = QueueOn; // on or off shows in its highlight
        AutoSwitchBox.IsChecked = _queue.AutoSwitch; // it can be changed on the overlay too
        if (_queue.Enabled || _proxyReady()) _keepMessage = false;
        if (!_keepMessage) StatusText.Text = _saveProblem ?? (!_queue.Enabled ? ReadyText() : _queue.Status);
        if (!IsVisible) return;

        int party = Math.Max(1, _party());
        foreach (var (queue, row) in _rows)
        {
            bool fits = party <= queue.MaxParty, learned = _queue.LearnedModes(queue, party) is not null;
            var options = _queue.Options(queue);
            int count = Chosen(queue).Count(options.Contains);
            // A queue the party is too big for stays ticked, so it comes back when the party shrinks.
            row.Tick.IsEnabled = fits;
            row.Name.Opacity = fits && (learned || !queue.Ranked) ? 1 : 0.5;
            row.Detail.Text = !fits ? $"Party limit {queue.MaxParty}"
                : !learned ? queue.Ranked || _queue.SearchedBefore ? "Search it once in MCC first" : "Search any queue once in MCC first"
                : queue.Ranked ? "Ready" : count == 0 ? "No modes ticked" : $"{count} of {options.Count} modes";
            row.Tick.ToolTip = !queue.Ranked || learned ? null
                : "Search it once in MCC with the proxy running, then cancel, so the Toolbox can learn your rank. It has to be in MCC's rotation now, and this is needed again every 7 days.";
        }
        foreach (var section in _sections)
        {
            int ticked = _options.Ticked(section.Key).Count;
            section.Count.Text = _options.IsOn(section.Key) ? $"{ticked} of {section.List.Children.Count} queues" : $"Off, {ticked} kept";
            if (section.Shown is not { } shown) continue;
            section.ModeNote!.Text = (_queue.LearnedModes(shown, party) is null
                ? $"Search {(_queue.SearchedBefore ? "this" : "any")} queue once in MCC with the proxy running, then cancel. The Toolbox needs to see MCC's settings{(_queue.SearchedBefore ? " for it" : "")}. " : "") +
                $"Party limit: {shown.MaxParty}. Tick only games you have installed. Click a game or mode name to tick all of it.";
            // A featured mode appeared, or MCC searched other modes in a queue the player has not changed here.
            if (!_queue.Options(shown).SequenceEqual(section.Options) || !section.Chosen.SetEquals(Chosen(shown))) Dispatcher.BeginInvoke(() => Show(section));
        }
        RefreshLive();
        RefreshHistory();
    }

    private int _historyShown = -1;

    private void RefreshHistory()
    {
        if (_queue.HistoryVersion == _historyShown) return;
        _historyShown = _queue.HistoryVersion;
        var rows = _queue.History;
        (HistoryEmpty.Visibility, HistoryGrid.Visibility) = rows.Count == 0 ? (Visibility.Visible, Visibility.Collapsed) : (Visibility.Collapsed, Visibility.Visible);
        HistoryGrid.Children.Clear();
        HistoryGrid.RowDefinitions.Clear();
        AddHistoryRow(["TIME", "QUEUE", "GAME AND MODE", "SERVER", "WHAT HAPPENED"], heading: true);
        foreach (var row in rows)
            AddHistoryRow([row.At.LocalDateTime.ToString(row.At.LocalDateTime.Date == DateTime.Today ? "HH:mm:ss" : "MMM d HH:mm"), row.Queue,
                row.Modes.Length > 0 ? row.Modes : "The playlist's own modes", row.Server.Length > 0 ? row.Server : "Not seen", row.Result], heading: false);
    }

    private void AddHistoryRow(string[] cells, bool heading)
    {
        HistoryGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        int row = HistoryGrid.RowDefinitions.Count - 1;
        if (!heading)
        {
            var line = new Border { BorderThickness = new Thickness(0, 1, 0, 0), IsHitTestVisible = false };
            line.SetResourceReference(Border.BorderBrushProperty, "SubtleBrush");
            Grid.SetColumnSpan(line, cells.Length);
            Place(HistoryGrid, line, row, 0);
        }
        for (int i = 0; i < cells.Length; i++)
        {
            var cell = Label(cells[i], heading ? 11 : 13, heading || i is 0 or 3 or 4 ? "MutedBrush" : "TextBrush", bold: heading || i == 1);
            (cell.TextWrapping, cell.Margin) = (TextWrapping.Wrap, new Thickness(0, 7, i == cells.Length - 1 ? 0 : 18, 7));
            Place(HistoryGrid, cell, row, i);
        }
    }

    // Everything here is Xbox's own answer, so it doubles as proof of what is really queued.
    private void RefreshLive()
    {
        var rows = _queue.Queues;
        LivePanel.Visibility = rows.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
        LiveRows.Children.Clear();
        foreach (var row in rows)
        {
            bool live = row.State == "searching" && DateTimeOffset.Now - row.ConfirmedAt < TimeSpan.FromMinutes(2);
            var heading = new TextBlock { Text = $"{(live ? "●" : "○")} {row.Name}   {row.State.ToUpperInvariant()}", FontWeight = FontWeights.Bold, Margin = new Thickness(0, 12, 0, 2) };
            heading.SetResourceReference(TextBlock.ForegroundProperty, live ? "GreenBrush" : "TextBrush");
            string confirmed = row.ConfirmedAt is { } at ? $"Xbox confirmed {Math.Max(0, (int)(DateTimeOffset.Now - at).TotalSeconds)} s ago" : "Not confirmed by Xbox";
            var detail = new TextBlock { Text = $"{row.Modes}\n{confirmed}  ·  ticket {row.Ticket[..Math.Min(8, row.Ticket.Length)]}", TextWrapping = TextWrapping.Wrap };
            detail.SetResourceReference(TextBlock.ForegroundProperty, "MutedBrush");
            LiveRows.Children.Add(heading);
            LiveRows.Children.Add(detail);
        }
        if (rows.Count == 0 || DateTimeOffset.Now - _matchesCheckedAt < TimeSpan.FromSeconds(15)) return;
        _matchesCheckedAt = DateTimeOffset.Now;
        _ = RefreshMatchesAsync();
    }

    private async Task RefreshMatchesAsync()
    {
        int? count = null;
        try { count = await _queue.CountMatchesAsync(CancellationToken.None); }
        catch (Exception ex) when (ex is System.Net.Http.HttpRequestException or OperationCanceledException or InvalidOperationException) { }
        MatchesText.Text = count switch
        {
            null => "Matches Xbox lists you in: could not check",
            > 1 => $"Matches Xbox lists you in: {count}. More than one means a stuck seat. Stop the proxy, then close MCC to clear it.",
            _ => $"Matches Xbox lists you in: {count}",
        };
    }
}
