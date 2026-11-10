using System.Collections;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Xml.Linq;
using HaloToolbox;

internal static class Program
{
    private static int _checks;
    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
            var app = new Application(); // No application startup, proxy, or network services.
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext(Dispatcher.CurrentDispatcher));
            var resourceXml = XDocument.Load("HaloToolbox/App.xaml");
            XNamespace ns = "http://schemas.microsoft.com/winfx/2006/xaml/presentation";
            var dictionary = new XElement(ns + "ResourceDictionary",
                new XAttribute(XNamespace.Xmlns + "x", "http://schemas.microsoft.com/winfx/2006/xaml"),
                resourceXml.Root!.Element(ns + "Application.Resources")!.Elements());
            app.Resources = (ResourceDictionary)System.Windows.Markup.XamlReader.Parse(dictionary.ToString());
            var bindingErrors = new StringWriter();
            PresentationTraceSources.DataBindingSource.Listeners.Add(new TextWriterTraceListener(bindingErrors));
            PresentationTraceSources.DataBindingSource.Switch.Level = SourceLevels.Error;

            App.SavedMccPath = args[0];
            var view = new Playlists();
            // Register an unshown window so application resource changes reach the visual tree.
            var host = new Window { Content = view, ShowInTaskbar = false };
            T Find<T>(string name) => (T)view.FindName(name);
            view.RaiseEvent(new RoutedEventArgs(FrameworkElement.LoadedEvent));
            WaitFor(() => Find<Button>("BtnRefresh").IsEnabled);
            Check(Find<TextBlock>("TxtNameStatus").Text == "Names loaded from MCC files · 15 playlists", "All visible playlist names resolve: " + Find<TextBlock>("TxtNameStatus").Text);
            Check(view.GetMatchmakingHoppers().Count > 0, "Startup uses the saved installation without reselecting its folder");
            Check(view.GetMatchmakingHoppers().Count > 0, "Synchronous hopper API remains available");
            Find<ComboBox>("CboSize").SelectedItem = "4V4";
            var picker = Find<ComboBox>("CboPlaylist");
            picker.SelectedItem = picker.Items.Cast<object>().Single(x => Value<string>(x, "Id") == "COMPOSER_PLAYLIST_MEDIUM");
            Layout(view, 1400);
            var list = Find<ItemsControl>("GroupList");
            var group = list.Items.Cast<object>().Single(x => Value<string>(x, "TagId") == "actionsack");
            Check(Value<IList>(group, "Entries").Count == 244, "Action Sack entry count");
            Check(Value<string>(group, "HeaderSummary") == "244 entries · 16,705 total weight", "Header has one current count");
            var expander = Descendants<Expander>(view).Single(x => ReferenceEquals(x.DataContext, group));
            expander.IsExpanded = true;
            Layout(view, 1400);
            var table = Descendants<DataGrid>(expander).Single();
            Check(table.Columns.Select(x => x.Header?.ToString()).SequenceEqual(new[] { "Game type", "Map / variant", "Game", "Group share" }), "Game type first column order");
            foreach (string variant in new[] { "H2A_Gungoose_CTF", "H4_CTF_HUSKY_132" })
            {
                table.SelectedItem = table.Items.Cast<object>().First(x => Value<string>(x, "GameVariant") == variant);
                Layout(view, 1400);
                Check(Descendants<TextBlock>(expander).Any(x => x.DataContext is PlaylistSetting { Label: "Score to win", Value: "3" } && x.Text == "3"), $"Decoded score renders for {variant}");
            }
            var dodgeball = table.Items.Cast<object>().Single(x => Value<string>(x, "GameVariant") == "dodgeball_010");
            table.SelectedItem = dodgeball;
            table.ScrollIntoView(dodgeball);
            Layout(view, 1400);
            Check(ReferenceEquals(Value<object>(group, "SelectedEntry"), dodgeball), "Table selection updates source details");
            Check(Descendants<TextBlock>(expander).Any(x => x.Text == "Dodgeball · Front Line"), "Selected detail heading renders");
            Check(Descendants<TextBlock>(expander).Any(x => x.Text == "MATCH SETTINGS"), "Match settings section renders");
            Check(Descendants<TextBlock>(expander).Any(x => x.Text == "Time limit") && Descendants<TextBlock>(expander).Any(x => x.Text == "2 min"), "Selected variant time limit renders");
            Check(Descendants<TextBlock>(expander).Any(x => x.Text == "Score to win") && Descendants<TextBlock>(expander).Any(x => x.Text == "100"), "Selected variant score renders");
            Check(Descendants<TextBlock>(expander).Any(x => x.DataContext is PlaylistSetting { Label: "Primary weapon", Value: "Plasma Pistol" } && x.Text == "Plasma Pistol"), "Starting weapon renders in the selected entry");
            var playerTraits = Descendants<Expander>(expander).Single(x => x.Header?.ToString() == "Player traits");
            Check(!playerTraits.IsExpanded, "Player traits start collapsed to keep match rules compact");
            playerTraits.IsExpanded = true;
            Layout(view, 1400);
            Check(Descendants<TextBlock>(playerTraits).Any(x => x.DataContext is PlaylistSetting { Label: "Gravity", Value: "200%" } && x.Text == "200%"), "Expanded player traits show the decoded value");
            Check(Descendants<Expander>(expander).Any(x => x.Header?.ToString() == "Source details" && !x.IsExpanded), "Source metadata is collapsible below match settings");
            Check(Value<string>(dodgeball, "WeightShareDisplay") == "0.9%", "Group-relative entry weight");
            Check(!Descendants<CheckBox>(view).Any(x => x.Content?.ToString() == "Show source IDs"), "Source ID checkbox removed");
            var weightLabel = Descendants<TextBlock>(expander).Single(x => x.Text == "of selected playlist weight");
            Check(weightLabel.TranslatePoint(new Point(), expander).X > expander.ActualWidth / 2, "Group summary stretches across the header");
            Snapshot(expander, "playlist-native-dark.png");
            var darkBrushes = new Dictionary<string, object>();
            foreach (var (key, color) in new[] { ("SurfaceBrush", "#FFFFFF"), ("PanelBrush", "#E2E8F0"),
                         ("TextBrush", "#1E293B"), ("MutedBrush", "#475569"), ("BorderBrush", "#CBD5E1"),
                         ("ComboSelectedBrush", "#DBEAFE"), ("AccentBrush", "#0284C7") })
            {
                darkBrushes[key] = app.Resources[key];
                app.Resources[key] = new SolidColorBrush((Color)ColorConverter.ConvertFromString(color));
            }
            Layout(view, 1400);
            Check(((SolidColorBrush)table.Background).Color == Colors.White, "Table follows the light theme");
            Snapshot(expander, "playlist-native-light.png");
            foreach (var (key, brush) in darkBrushes) app.Resources[key] = brush;

            // The table fits the existing app's narrower content area and scrolls if needed.
            Layout(view, 1040);
            Check(table.ActualWidth <= expander.ActualWidth, "Table stays inside the group at narrow window widths");
            Snapshot(expander, "playlist-native-narrow.png");
            Check(Descendants<ItemsControl>(playerTraits).All(x => x.ActualWidth <= expander.ActualWidth), "Trait cards stay within the narrow panel");

            var pageScroll = Find<ScrollViewer>("PlaylistPageScroll");
            var tableScroll = Descendants<ScrollViewer>(table).First();
            tableScroll.ScrollToTop();
            pageScroll.ScrollToTop();
            Layout(view, 1040);
            Wheel(tableScroll, -120);
            Layout(view, 1040);
            Check(tableScroll.VerticalOffset > 0 && pageScroll.VerticalOffset == 0, "Wheel scrolls the table before the page");
            tableScroll.ScrollToBottom();
            Layout(view, 1040);
            Wheel(tableScroll, -120);
            Layout(view, 1040);
            Check(pageScroll.VerticalOffset > 0, "Wheel continues down the page at the table bottom");
            tableScroll.ScrollToTop();
            Layout(view, 1040);
            double pageOffset = pageScroll.VerticalOffset;
            Wheel(tableScroll, 120);
            Layout(view, 1040);
            Check(pageScroll.VerticalOffset < pageOffset, "Wheel continues up the page at the table top");

            var search = Find<TextBox>("TxtPlaylistSearch");
            int totalEntries = list.Items.Cast<object>().Sum(x => Value<IList>(x, "Entries").Count);
            string totalWeight = Find<TextBlock>("TxtWeightTotal").Text;
            string selectedName = Find<TextBlock>("TxtPlaylistName").Text;
            foreach (string query in new[] { "DODGEBALL", "front line", "halo 3 dodge", "dodgeball_010", "  dodgeball   " })
            {
                search.Text = query;
                var found = list.Items.Cast<object>().SelectMany(x => Value<IList>(x, "Entries").Cast<object>()).ToList();
                Check(found.Count == 1 && ReferenceEquals(found[0], dodgeball), "Search matches: " + query);
                Check(Value<string>(found[0], "WeightShareDisplay") == "0.9%" && Find<TextBlock>("TxtWeightTotal").Text == totalWeight, "Searching preserves playlist weights");
            }
            var matchingGroup = list.Items.Cast<object>().Single();
            Check(Value<bool>(matchingGroup, "IsExpanded"), "Search automatically expands matching groups");
            Check(Value<string>(matchingGroup, "HeaderSummary") == "1 of 244 entries · 16,705 group weight", "Search header distinguishes matches from full group");
            Check(ReferenceEquals(Value<object>(matchingGroup, "SelectedEntry"), dodgeball), "Search retains a matching selected entry");
            Layout(view, 1040);
            Snapshot(view, "playlist-search.png");
            pageScroll.ScrollToTop();
            Layout(view, 1040, 600);
            var shortTableScroll = Descendants<ScrollViewer>(Descendants<DataGrid>(list).Single()).First();
            Wheel(shortTableScroll, -120);
            Layout(view, 1040, 600);
            Check(shortTableScroll.ScrollableHeight == 0 && pageScroll.VerticalOffset > 0, "Wheel scrolls the page over a short search result");
            Layout(view, 1040);
            search.Text = "Foundry";
            Check(list.Items.Cast<object>().SelectMany(x => Value<IList>(x, "Entries").Cast<object>()).Contains(dodgeball), "Search includes base maps");
            search.Text = "zzzz-no-such-playlist-entry";
            Check(list.Items.Count == 0 && Find<Border>("EmptyState").Visibility == Visibility.Visible, "No-match search state");
            Check(Find<TextBlock>("TxtPlaylistName").Text == selectedName, "No-match search preserves playlist context");
            Find<Button>("BtnClearPlaylistSearch").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Check(search.Text.Length == 0 && list.Items.Cast<object>().Sum(x => Value<IList>(x, "Entries").Count) == totalEntries, "Clear restores all matching game/category rows");
            Check(!Find<Button>("BtnClearPlaylistSearch").IsEnabled, "Clear disables for empty search");

            foreach (var button in Find<WrapPanel>("GamePanel").Children.OfType<Button>().Where(b => (string)b.Tag != "Halo 3").ToArray())
                button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            var filtered = list.Items.Cast<object>().Single(x => Value<string>(x, "TagId") == "actionsack");
            var rows = Value<IList>(filtered, "Entries").Cast<object>().ToList();
            Check(rows.All(x => Value<string>(x, "GameDisplay") == "Halo 3"), "Game filtering still works");
            Check(Value<string>(filtered, "HeaderSummary").StartsWith(rows.Count + " entries"), "Filtered header uses filtered count");
            Check(Math.Abs(rows.Sum(x => Value<double>(x, "WeightShare")) - 1) < 0.00001, "Filtered group shares sum to one");
            search.Text = "Paintball";
            Check(list.Items.Count == 0, "Search respects excluded games");
            search.Clear();

            Find<Button>("BtnRefresh").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            WaitFor(() => Find<Button>("BtnRefresh").IsEnabled);
            Check(Value<string>(picker.SelectedItem, "Id") == "COMPOSER_PLAYLIST_MEDIUM", "Reload preserves playlist selection");
            Find<Button>("BtnRanked").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Check(list.Items.Cast<object>().All(x => Value<string>(x, "DisplayName") != "Unknown"), "Untagged ranked groups have descriptive headers");
            Check(list.Items.Count > 0, "Ranked entries remain available");

            view.SetMccInstallationPath(args[0]);
            Find<Button>("BtnRefresh").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            view.SetMccInstallationPath(Path.Combine(args[0], "missing-installation-test"));
            WaitFor(() => Find<Button>("BtnRefresh").IsEnabled);
            // Drain the first background request as well; it must not repopulate the missing root.
            var until = Stopwatch.StartNew();
            while (until.ElapsedMilliseconds < 500) Pump();
            Check(list.Items.Count == 0, "A stale reload cannot repopulate a different installation");
            view.SetMccInstallationPath(args[0]);
            WaitFor(() => Find<Button>("BtnRefresh").IsEnabled);
            Check(list.Items.Count > 0, "Returning to a valid installation reloads names");
            PresentationTraceSources.DataBindingSource.Flush();
            Check(bindingErrors.ToString().Length == 0, "No WPF binding errors: " + bindingErrors);
            Console.WriteLine($"PASS: {_checks} native UI checks. Screenshots: {AppContext.BaseDirectory}");
            app.Shutdown();
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
    }

    private static T Value<T>(object item, string name) => (T)item.GetType().GetProperty(name)!.GetValue(item)!;
    private static void Wheel(UIElement source, int delta) => source.RaiseEvent(
        new MouseWheelEventArgs(Mouse.PrimaryDevice, Environment.TickCount, delta)
        { RoutedEvent = Mouse.PreviewMouseWheelEvent, Source = source });
    private static void Check(bool passed, string message)
    {
        if (!passed) throw new Exception(message);
        _checks++; Console.WriteLine("PASS: " + message);
    }
    private static void Pump() => Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ContextIdle);
    private static void WaitFor(Func<bool> condition)
    {
        var timer = Stopwatch.StartNew();
        while (!condition())
        {
            if (timer.Elapsed > TimeSpan.FromSeconds(20)) throw new TimeoutException("Playlist load did not finish.");
            Pump(); Thread.Sleep(10);
        }
        Pump();
    }
    private static void Layout(FrameworkElement view, int width, int height = 1200)
    {
        view.Measure(new Size(width, height)); view.Arrange(new Rect(0, 0, width, height)); view.UpdateLayout(); Pump(); view.UpdateLayout();
    }
    private static IEnumerable<T> Descendants<T>(DependencyObject root) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var child = VisualTreeHelper.GetChild(root, i);
            if (child is T result) yield return result;
            foreach (var nested in Descendants<T>(child)) yield return nested;
        }
    }
    private static void Snapshot(FrameworkElement view, string file)
    {
        var bitmap = new RenderTargetBitmap((int)Math.Ceiling(view.ActualWidth), (int)Math.Ceiling(view.ActualHeight), 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(view);
        var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
        using var output = File.Create(Path.Combine(AppContext.BaseDirectory, file)); encoder.Save(output);
    }
}
