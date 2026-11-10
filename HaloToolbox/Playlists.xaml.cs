using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Xml.Linq;

namespace HaloToolbox;

public partial class Playlists : UserControl
{
    private const string RotationDataPath = "Data\\playlist-rotations.csv";
    private const string RotationDataResourceName = "HaloToolbox.Data.playlist-rotations.csv";

    private readonly ObservableCollection<PlaylistViewGroup> _visibleGroups = new();
    private readonly List<PlaylistViewSummary> _allPlaylists = new();
    private readonly HashSet<string> _selectedTagIds = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _selectedGames = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _expandedGroupIds = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<PlaylistRotationRecord> _allRotationRecords = new();
    private readonly ObservableCollection<PlaylistRotationViewRow> _confirmedRotationRows = new();
    private bool _loaded;
    private PlaylistMode _mode = PlaylistMode.Social;
    private string _mccInstallationPath = App.LoadMccInstallationPath();
    private int _loadVersion;

    private static readonly string[] GameOrder =
    [
        "Halo: Reach",
        "Halo CE",
        "Halo 2",
        "Halo 2A",
        "Halo 3",
        "Halo 3: ODST",
        "Halo 4"
    ];

    public Playlists()
    {
        InitializeComponent();
        GroupList.ItemsSource = _visibleGroups;
        GridConfirmedRotations.ItemsSource = _confirmedRotationRows;
    }

    private void Playlists_PreviewMouseWheel(object sender, MouseWheelEventArgs e)
    {
        if (e.Handled || e.Delta == 0) return;

        // Prefer the table under the pointer. At its limits (or over a short
        // result list), let the page scroll instead of swallowing the wheel.
        for (DependencyObject? current = e.OriginalSource as DependencyObject;
             current is not null;
             current = current is Visual or System.Windows.Media.Media3D.Visual3D
                 ? VisualTreeHelper.GetParent(current) : LogicalTreeHelper.GetParent(current))
        {
            if (current is ScrollViewer scroll && scroll.IsEnabled &&
                (e.Delta > 0 ? scroll.VerticalOffset > 0 : scroll.VerticalOffset < scroll.ScrollableHeight))
            {
                scroll.RaiseEvent(new MouseWheelEventArgs(e.MouseDevice, e.Timestamp, e.Delta)
                {
                    RoutedEvent = Mouse.MouseWheelEvent,
                    Source = scroll
                });
                e.Handled = true;
                return;
            }
            if (ReferenceEquals(current, this)) break;
        }
    }

    private void Playlists_Loaded(object sender, RoutedEventArgs e)
    {
        if (_loaded)
        {
            UpdateCurrentRotationSummary();
            return;
        }
        _loaded = true;

        CboScheduleFilter.ItemsSource = Enum.GetValues<RotationScheduleFilter>();
        CboScheduleFilter.SelectedItem = RotationScheduleFilter.All;
        DpRotationDate.SelectedDate = DateTime.Today;

        LoadPlaylists();
        LoadRotationSchedule();
    }

    private void BtnRefresh_Click(object sender, RoutedEventArgs e)
    {
        LoadPlaylists();
    }

    private void BtnReloadSchedule_Click(object sender, RoutedEventArgs e) => LoadRotationSchedule();

    public void SetMccInstallationPath(string path)
    {
        var normalizedPath = string.IsNullOrWhiteSpace(path) ? App.DefaultMccPath : path.Trim();
        if (_mccInstallationPath.Equals(normalizedPath, StringComparison.OrdinalIgnoreCase))
            return;

        _mccInstallationPath = normalizedPath;
        _allPlaylists.Clear();
        if (_loaded)
            LoadPlaylists();
    }

    public IReadOnlyList<MatchmakingHopperDefinition> GetMatchmakingHoppers()
    {
        // Population callers need hopper definitions synchronously, not variant file I/O.
        List<PlaylistViewSummary> playlists;
        try { playlists = _allPlaylists.Count > 0 ? _allPlaylists : ReadPlaylists(GetPlaylistXmlPath(), null); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.Xml.XmlException) { return Array.Empty<MatchmakingHopperDefinition>(); }
        return playlists
            .Where(x => !string.IsNullOrWhiteSpace(x.HopperName))
            .GroupBy(x => x.HopperName, StringComparer.OrdinalIgnoreCase)
            .Select(group =>
            {
                var playlist = group.First();
                string displayName = GetPopulationDisplayName(group.Key, group.ToArray());
                return new MatchmakingHopperDefinition(
                    group.Key,
                    displayName,
                    playlist.ModeLabel,
                    playlist.SizeLabel);
            })
            .OrderBy(x => x.Mode, StringComparer.OrdinalIgnoreCase)
            .ThenBy(x => x.Size, StringComparer.OrdinalIgnoreCase)
            .ThenBy(x => x.DisplayName, StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }

    private static string GetPopulationDisplayName(string hopperName, IReadOnlyList<PlaylistViewSummary> playlists) =>
        hopperName switch
        {
            "Cascade2PTeamMix" => "1v1",
            "Cascade4PTeamMix" => "Social 2s",
            "Cascade8PTeamMix" => "Social 4s",
            "Cascade16PTeamMix" => "Big Team Battle",
            "Cascade12PTeamMix" => "Invasion",
            "Cascade4PFFAMix" => "Firefight 4s",
            "Cascade8PFFAMix" => "Rumble Pit / FFA",
            "Cascade8PTeamRanked" => "Halo 3 Ranked Team Slayer",
            "Cascade4PTeamRanked" => "Ranked 2v2 (H3 Hardcore / HCE Hardcore)",
            _ => playlists[0].SelectionName
        };

    private void BtnRotationSchedule_Click(object sender, RoutedEventArgs e)
    {
        var expanded = RotationScheduleView.Visibility != Visibility.Visible;
        RotationScheduleView.Visibility = expanded ? Visibility.Visible : Visibility.Collapsed;
        BtnRotationSchedule.Content = expanded ? "COLLAPSE SCHEDULE ^" : "EXPLORE SCHEDULE v";
        if (expanded)
            ApplyRotationFilters();
    }
    private void BtnSocial_Click(object sender, RoutedEventArgs e) => SetMode(PlaylistMode.Social);
    private void BtnRanked_Click(object sender, RoutedEventArgs e) => SetMode(PlaylistMode.Ranked);
    private void CboSize_SelectionChanged(object sender, SelectionChangedEventArgs e) => RefreshPlaylistsForMode();
    private void CboPlaylist_SelectionChanged(object sender, SelectionChangedEventArgs e) => RefreshSelection();
    private void CboScheduleFilter_SelectionChanged(object sender, SelectionChangedEventArgs e) => ApplyRotationFilters();
    private void CboScheduleSearch_SelectionChanged(object sender, SelectionChangedEventArgs e) => ApplyRotationFilters();
    private void DpRotationDate_SelectedDateChanged(object sender, SelectionChangedEventArgs e) => ApplyRotationFilters();

    private void GridConfirmedRotations_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (GridConfirmedRotations.SelectedItem is PlaylistRotationViewRow row)
            UpdateRotationSummary(row.Source);
    }

    private async void LoadPlaylists()
    {
        int version = ++_loadVersion;
        var root = _mccInstallationPath;
        var playlistXmlPath = GetPlaylistXmlPath();
        BtnRefresh.IsEnabled = false;
        TxtNameStatus.Text = "Reading map and game type names from MCC files…";
        try
        {
            if (!File.Exists(playlistXmlPath))
            {
                _allPlaylists.Clear();
                _visibleGroups.Clear();
                CboPlaylist.ItemsSource = null;
                ShowEmpty($"Playlist XML not found at:{Environment.NewLine}{playlistXmlPath}");
                TxtNameStatus.Text = "Playlist data unavailable.";
                return;
            }
            var playlists = await Task.Run(() => ReadPlaylists(playlistXmlPath, new PlaylistNameResolver(root)));
            if (version != _loadVersion) return;
            var previousMode = _mode;
            var previousSize = CboSize.SelectedItem as string;
            var previousId = (CboPlaylist.SelectedItem as PlaylistViewSummary)?.Id;
            _allPlaylists.Clear();
            _allPlaylists.AddRange(playlists);
            SetMode(previousMode);
            if (previousSize is not null && CboSize.Items.Contains(previousSize)) CboSize.SelectedItem = previousSize;
            var previous = _allPlaylists.FirstOrDefault(x => x.Id == previousId);
            if (previous is not null && CboPlaylist.Items.Contains(previous)) CboPlaylist.SelectedItem = previous;
            int fallbacks = playlists.SelectMany(x => x.Entries).Count(x => x.HasNameFallback);
            TxtNameStatus.Text = fallbacks == 0
                ? $"Names loaded from MCC files · {playlists.Count} playlists"
                : $"Names loaded · {fallbacks:N0} entries use a labeled name fallback";
        }
        catch (Exception ex)
        {
            if (version != _loadVersion) return;
            _allPlaylists.Clear();
            _visibleGroups.Clear();
            CboPlaylist.ItemsSource = null;
            TxtNameStatus.Text = "Playlist data unavailable.";
            ShowEmpty("Failed to load playlist data." + Environment.NewLine + ex.Message);
        }
        finally { if (version == _loadVersion) BtnRefresh.IsEnabled = true; }
    }

    private static List<PlaylistViewSummary> ReadPlaylists(string path, PlaylistNameResolver? names)
    {
        if (!File.Exists(path)) return new();
        var doc = XDocument.Load(path);
        var mixTags = doc.Descendants("MixTag")
            .Where(x => !string.IsNullOrWhiteSpace((string?)x.Attribute("id")))
            .GroupBy(x => (string)x.Attribute("id")!, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(x => x.Key, x => (string?)x.First().Attribute("name") ?? "", StringComparer.OrdinalIgnoreCase);
        return doc.Descendants("Playlist")
            .Where(x => !ParseBool((string?)x.Attribute("isDebug")))
            .Select(x => ParsePlaylist(x, mixTags, names)).OfType<PlaylistViewSummary>().ToList();
    }

    private string GetPlaylistXmlPath() =>
        Path.Combine(_mccInstallationPath, "data", "careerdb", "findgamehopperdb-v4.xml");

    private void LoadRotationSchedule()
    {
        try
        {
            _allRotationRecords.Clear();
            _confirmedRotationRows.Clear();
            UpdateCurrentRotationSummary();
            TxtScheduleHint.Text = "Jump to any week and inspect the featured playlists.";

            var dataPath = Path.Combine(AppContext.BaseDirectory, RotationDataPath);
            IEnumerable<string> lines;
            if (File.Exists(dataPath))
            {
                lines = File.ReadLines(dataPath);
            }
            else
            {
                using var stream = typeof(Playlists).Assembly.GetManifestResourceStream(RotationDataResourceName);
                if (stream is null)
                {
                    TxtConfirmedSummary.Text = "Embedded rotation schedule data was not found.";
                    return;
                }

                using var reader = new StreamReader(stream);
                var embeddedLines = new List<string>();
                while (reader.ReadLine() is { } line)
                    embeddedLines.Add(line);
                lines = embeddedLines;
            }

            foreach (var line in lines.Skip(1))
            {
                if (string.IsNullOrWhiteSpace(line))
                    continue;

                var parts = line.Split('|');
                if (parts.Length < 6)
                    continue;

                if (!DateOnly.TryParseExact(parts[0], "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var date))
                    continue;

                _allRotationRecords.Add(new PlaylistRotationRecord
                {
                    Date = date,
                    SocialPlaylist = NormalizeRotationCell(parts[1]),
                    Ranked4v4Playlist = NormalizeRotationCell(parts[2]),
                    Ranked2v2Playlist = NormalizeRotationCell(parts[3]),
                    Status = ParseRotationStatus(parts[4]),
                    SourceNote = NormalizeRotationCell(parts[5])
                });
            }

            _allRotationRecords.Sort((a, b) => a.Date.CompareTo(b.Date));
            UpdateCurrentRotationSummary();
            PopulateRotationSearchValues();
            ApplyRotationFilters();
        }
        catch (Exception ex)
        {
            _allRotationRecords.Clear();
            _confirmedRotationRows.Clear();
            UpdateCurrentRotationSummary();
            TxtConfirmedSummary.Text = "Failed to load rotation schedule." + Environment.NewLine + ex.Message;
        }
    }

    private void SetMode(PlaylistMode mode)
    {
        _mode = mode;
        ApplyModeButtonState();
        PopulateSizes();
        RefreshPlaylistsForMode();
    }

    private void ApplyModeButtonState()
    {
        ApplyModeButton(BtnSocial, _mode == PlaylistMode.Social);
        ApplyModeButton(BtnRanked, _mode == PlaylistMode.Ranked);
        TxtSelectionLabel.Text = _mode == PlaylistMode.Social ? "SOCIAL PLAYLIST" : "RANKED PLAYLIST";
        TxtCategoriesLabel.Text = _mode == PlaylistMode.Social ? "GAME CATEGORIES INCLUDED" : "GAMES INCLUDED";
    }

    private static void ApplyModeButton(Button button, bool active)
    {
        if (active)
        {
            button.BorderBrush = (Brush)Application.Current.Resources["AccentBrush"];
            button.Foreground = (Brush)Application.Current.Resources["AccentBrush"];
            button.Background = new SolidColorBrush(Color.FromArgb(0x18, 0x00, 0xC8, 0xFF));
        }
        else
        {
            button.BorderBrush = new SolidColorBrush(Color.FromRgb(0x2A, 0x32, 0x38));
            button.Foreground = new SolidColorBrush(Color.FromRgb(0x7D, 0x85, 0x90));
            button.Background = Brushes.Transparent;
        }
    }

    private void PopulateSizes()
    {
        var sizes = _allPlaylists
            .Where(MatchesCurrentMode)
            .Select(x => x.SizeLabel)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(SizeSortKey)
            .ToList();

        CboSize.ItemsSource = sizes;
        CboSize.SelectedIndex = sizes.Count > 0 ? 0 : -1;
    }

    private void RefreshPlaylistsForMode()
    {
        if (CboSize.SelectedItem is not string size)
        {
            CboPlaylist.ItemsSource = null;
            ShowEmpty("No playlists are available for the selected mode.");
            return;
        }

        var playlists = _allPlaylists
            .Where(MatchesCurrentMode)
            .Where(x => x.SizeLabel.Equals(size, StringComparison.OrdinalIgnoreCase))
            .OrderBy(x => x.SelectionName, StringComparer.OrdinalIgnoreCase)
            .ToList();

        CboPlaylist.ItemsSource = playlists;
        CboPlaylist.DisplayMemberPath = nameof(PlaylistViewSummary.SelectionName);
        CboPlaylist.Text = "";
        CboPlaylist.SelectedIndex = playlists.Count > 0 ? 0 : -1;
        RefreshSelection();
    }

    private void RefreshSelection()
    {
        BuildTagButtons();
        RefreshVisibleGroups();
    }

    private void BuildTagButtons()
    {
        TagPanel.Children.Clear();
        GamePanel.Children.Clear();
        _selectedTagIds.Clear();
        _selectedGames.Clear();

        if (CboPlaylist.SelectedItem is not PlaylistViewSummary selected)
            return;

        foreach (var game in selected.Entries
                     .Select(x => x.GameDisplay)
                     .Distinct(StringComparer.OrdinalIgnoreCase)
                     .OrderBy(GameSortKey)
                     .ThenBy(x => x, StringComparer.OrdinalIgnoreCase))
        {
            _selectedGames.Add(game);
            GamePanel.Children.Add(CreateGameToggle(game, true));
        }

        if (_mode == PlaylistMode.Social)
        {
            foreach (var group in selected.TagGroups.OrderBy(x => x.DisplayName, StringComparer.OrdinalIgnoreCase))
            {
                _selectedTagIds.Add(group.TagId);
                TagPanel.Children.Add(CreateTagToggle(group.DisplayName, group.TagId, true));
            }
            return;
        }

        foreach (var group in selected.TagGroups.OrderBy(x => x.DisplayName, StringComparer.OrdinalIgnoreCase))
            TagPanel.Children.Add(CreateStaticChip(group.DisplayName));
    }

    private Button CreateGameToggle(string label, bool isSelected)
    {
        var button = new Button
        {
            Content = label,
            Tag = label,
            Margin = new Thickness(0, 0, 8, 8),
            Padding = new Thickness(12, 6, 12, 6),
            FontFamily = new FontFamily("Consolas"),
            FontSize = 10,
            BorderThickness = new Thickness(1),
            Cursor = System.Windows.Input.Cursors.Hand
        };

        ApplyTagButtonState(button, isSelected);
        button.Click += GameButton_Click;
        return button;
    }

    private Button CreateTagToggle(string label, string tagId, bool isSelected)
    {
        var button = new Button
        {
            Content = label,
            Tag = tagId,
            Margin = new Thickness(0, 0, 8, 8),
            Padding = new Thickness(12, 6, 12, 6),
            FontFamily = new FontFamily("Consolas"),
            FontSize = 10,
            BorderThickness = new Thickness(1),
            Cursor = System.Windows.Input.Cursors.Hand
        };

        ApplyTagButtonState(button, isSelected);
        button.Click += TagButton_Click;
        return button;
    }

    private Border CreateStaticChip(string label)
    {
        return new Border
        {
            Margin = new Thickness(0, 0, 8, 8),
            Padding = new Thickness(12, 6, 12, 6),
            CornerRadius = new CornerRadius(4),
            BorderThickness = new Thickness(1),
            BorderBrush = new SolidColorBrush(Color.FromRgb(0x2A, 0x32, 0x38)),
            Background = new SolidColorBrush(Color.FromArgb(0x10, 0xFF, 0xFF, 0xFF)),
            Child = new TextBlock
            {
                Text = label,
                FontFamily = new FontFamily("Consolas"),
                FontSize = 10,
                Foreground = (Brush)Application.Current.Resources["TextBrush"]
            }
        };
    }

    private void TagButton_Click(object sender, RoutedEventArgs e)
    {
        if (sender is not Button button || button.Tag is not string tagId) return;

        if (_selectedTagIds.Contains(tagId))
            _selectedTagIds.Remove(tagId);
        else
            _selectedTagIds.Add(tagId);

        ApplyTagButtonState(button, _selectedTagIds.Contains(tagId));
        RefreshVisibleGroups();
    }

    private void GameButton_Click(object sender, RoutedEventArgs e)
    {
        if (sender is not Button button || button.Tag is not string game) return;

        if (_selectedGames.Contains(game))
            _selectedGames.Remove(game);
        else
            _selectedGames.Add(game);

        ApplyTagButtonState(button, _selectedGames.Contains(game));
        RefreshVisibleGroups();
    }

    private void GroupExpander_Expanded(object sender, RoutedEventArgs e)
    {
        if (!string.IsNullOrWhiteSpace(TxtPlaylistSearch.Text)) return;
        if (sender is Expander { Tag: string tagId })
            _expandedGroupIds.Add(tagId);
    }

    private void GroupExpander_Collapsed(object sender, RoutedEventArgs e)
    {
        if (!string.IsNullOrWhiteSpace(TxtPlaylistSearch.Text)) return;
        if (sender is Expander { Tag: string tagId })
            _expandedGroupIds.Remove(tagId);
    }

    private static void ApplyTagButtonState(Button button, bool selected)
    {
        if (selected)
        {
            button.Background = new SolidColorBrush(Color.FromArgb(0x18, 0x00, 0xC8, 0xFF));
            button.BorderBrush = (Brush)Application.Current.Resources["AccentBrush"];
            button.Foreground = (Brush)Application.Current.Resources["AccentBrush"];
        }
        else
        {
            button.Background = Brushes.Transparent;
            button.BorderBrush = new SolidColorBrush(Color.FromRgb(0x2A, 0x32, 0x38));
            button.Foreground = new SolidColorBrush(Color.FromRgb(0x7D, 0x85, 0x90));
        }
    }

    private void RefreshVisibleGroups()
    {
        var selections = _visibleGroups.ToDictionary(x => x.TagId, x => x.SelectedEntry, StringComparer.OrdinalIgnoreCase);
        _visibleGroups.Clear();

        if (CboPlaylist.SelectedItem is not PlaylistViewSummary selected)
        {
            TxtSearchSummary.Text = "";
            ShowEmpty("Select a playlist to view its hopper entries.");
            return;
        }

        var terms = TxtPlaylistSearch.Text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        // Text search only hides rows; it must not change their playlist weights.
        var materialized = selected.TagGroups
            .Where(x => _mode != PlaylistMode.Social || _selectedTagIds.Count == 0 || _selectedTagIds.Contains(x.TagId))
            .Select(group =>
            {
                var eligible = group.Entries.Where(e => _selectedGames.Contains(e.GameDisplay)).ToList();
                int weight = eligible.Sum(e => e.Weight);
                foreach (var entry in eligible) entry.WeightShare = weight <= 0 ? 0 : (double)entry.Weight / weight;
                var matches = eligible.Where(e => e.MatchesSearch(terms, group.DisplayName)).ToList();
                var previousSelection = selections.GetValueOrDefault(group.TagId);
                return new PlaylistViewGroup
                {
                    TagId = group.TagId,
                    DisplayName = group.DisplayName,
                    TotalWeight = weight,
                    TotalEntryCount = eligible.Count,
                    IsExpanded = terms.Length > 0 || _expandedGroupIds.Contains(group.TagId),
                    SelectedEntry = previousSelection is not null && matches.Contains(previousSelection) ? previousSelection : null,
                    Entries = matches
                };
            }).OrderBy(x => x.DisplayName, StringComparer.OrdinalIgnoreCase).ToList();
        var totalWeight = materialized.Sum(x => x.TotalWeight);
        foreach (var group in materialized)
            group.TotalPlaylistWeight = totalWeight;
        foreach (var group in materialized.Where(x => x.Entries.Count > 0))
            _visibleGroups.Add(group);

        int matchesCount = materialized.Sum(x => x.Entries.Count);
        int eligibleCount = materialized.Sum(x => x.TotalEntryCount);
        TxtSearchSummary.Text = terms.Length == 0 ? $"{eligibleCount:N0} entries" : $"{matchesCount:N0} of {eligibleCount:N0} entries match";

        TxtPlaylistName.Text = selected.SelectionName;
        TxtPlaylistSubtitle.Text = $"{selected.ModeLabel}  •  {selected.SizeLabel}  •  {selected.PlayerSummary}";
        TxtPlayerCount.Text = selected.EffectivePlayerCount;
        TxtPartySize.Text = selected.MaxPartySize;
        TxtTeamSize.Text = selected.TeamSizeDisplay;
        TxtEntryCount.Text = matchesCount.ToString();
        TxtWeightTotal.Text = totalWeight.ToString();

        if (_visibleGroups.Count == 0)
        {
            TxtEmpty.Text = terms.Length > 0 ? "No entries match your search. Try another name or clear the search." : "No entries matched the current game and category selection.";
            EmptyState.Visibility = Visibility.Visible;
        }
        else
            HideEmpty();
    }

    private void PlaylistSearch_TextChanged(object sender, TextChangedEventArgs e)
    {
        if (BtnClearPlaylistSearch is null || TxtSearchSummary is null) return;
        BtnClearPlaylistSearch.IsEnabled = TxtPlaylistSearch.Text.Length > 0;
        RefreshVisibleGroups();
    }

    private void ClearPlaylistSearch_Click(object sender, RoutedEventArgs e)
    {
        TxtPlaylistSearch.Clear();
        TxtPlaylistSearch.Focus();
    }

    private void PlaylistSearch_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.Escape) return;
        TxtPlaylistSearch.Clear();
        e.Handled = true;
    }

    private void ApplyRotationFilters()
    {
        if (_allRotationRecords.Count == 0)
            return;

        var selectedDate = DateOnly.FromDateTime((DpRotationDate.SelectedDate ?? DateTime.Today).Date);
        var filter = CboScheduleFilter.SelectedItem is RotationScheduleFilter value ? value : RotationScheduleFilter.All;
        var selectedPlaylist = CboScheduleSearch.SelectedItem as string;
        if (string.Equals(selectedPlaylist, "All Playlists", StringComparison.OrdinalIgnoreCase))
            selectedPlaylist = "";

        IEnumerable<PlaylistRotationRecord> filtered = _allRotationRecords;
        if (!string.IsNullOrWhiteSpace(selectedPlaylist))
        {
            filtered = filtered.Where(x =>
                MatchesRotationSelection(x.SocialPlaylist, selectedPlaylist) ||
                MatchesRotationSelection(x.Ranked4v4Playlist, selectedPlaylist) ||
                MatchesRotationSelection(x.Ranked2v2Playlist, selectedPlaylist));
        }

        _confirmedRotationRows.Clear();

        foreach (var record in filtered)
        {
            var row = PlaylistRotationViewRow.FromRecord(record, selectedDate, filter);
            if (row is null)
                continue;

            _confirmedRotationRows.Add(row);
        }

        TxtConfirmedSummary.Text = $"{_confirmedRotationRows.Count} rotation weeks loaded  •  coverage {_allRotationRecords.First().Date:MMM d, yyyy} to {_allRotationRecords.Last().Date:MMM d, yyyy}";

        var selectedRecord = filtered
            .Where(x => x.Date <= selectedDate)
            .OrderByDescending(x => x.Date)
            .FirstOrDefault()
            ?? filtered.OrderBy(x => x.Date).FirstOrDefault()
            ?? _allRotationRecords.First();

        UpdateRotationSummary(selectedRecord);
        SelectCurrentRows(selectedRecord.Date);
    }

    private void SelectCurrentRows(DateOnly date)
    {
        var selectedRow = _confirmedRotationRows.FirstOrDefault(x => x.Source.Date == date);
        GridConfirmedRotations.SelectedItem = selectedRow;

        if (selectedRow is not null)
        {
            GridConfirmedRotations.UpdateLayout();
            GridConfirmedRotations.ScrollIntoView(selectedRow);
        }
    }

    private void UpdateRotationSummary(PlaylistRotationRecord selectedRecord)
    {
        TxtScheduleHint.Text = $"Selected week: {selectedRecord.Date:MMM d, yyyy} ({selectedRecord.Status})" +
                               (string.IsNullOrWhiteSpace(selectedRecord.SourceNote) ? "" : $"  |  note: {selectedRecord.SourceNote}");
    }

    private void UpdateCurrentRotationSummary()
    {
        var today = DateOnly.FromDateTime(DateTime.Today);
        var activeRecord = _allRotationRecords
            .Where(x => x.Date <= today)
            .OrderByDescending(x => x.Date)
            .FirstOrDefault();

        if (activeRecord is null)
        {
            TxtRotationStatus.Text = "UNAVAILABLE";
            TxtCurrentWeek.Text = "No current rotation data available.";
            TxtNextReset.Text = "Explore the schedule for available history.";
            TxtCurrentSocial.Text = TxtCurrentRanked4v4.Text = TxtCurrentRanked2v2.Text = "-";
            TxtCurrentSocialMeta.Text = TxtCurrentRanked4v4Meta.Text = TxtCurrentRanked2v2Meta.Text = "";
            return;
        }

        var currentWeek = today < activeRecord.Date.AddDays(7);
        TxtRotationStatus.Text = !currentWeek ? "LATEST AVAILABLE" :
            activeRecord.Status == PlaylistRotationStatus.Estimated ? "CURRENT WEEK / ESTIMATED" : "CURRENT WEEK / CONFIRMED";
        TxtCurrentWeek.Text = $"{activeRecord.Date:MMM d} - {activeRecord.Date.AddDays(6):MMM d, yyyy}";
        TxtNextReset.Text = currentWeek
            ? $"Next rotation: {activeRecord.Date.AddDays(7):dddd, MMM d}"
            : "Schedule does not cover the current week.";

        var activeSocial = ResolveLaneValue(activeRecord, RotationScheduleFilter.Social, out var socialSource);
        var activeRanked4v4 = ResolveLaneValue(activeRecord, RotationScheduleFilter.Ranked4v4, out var ranked4v4Source);
        var activeRanked2v2 = ResolveLaneValue(activeRecord, RotationScheduleFilter.Ranked2v2, out var ranked2v2Source);

        TxtCurrentSocial.Text = DisplayRotationCell(activeSocial);
        TxtCurrentRanked4v4.Text = DisplayRotationCell(activeRanked4v4);
        TxtCurrentRanked2v2.Text = DisplayRotationCell(activeRanked2v2);
        TxtCurrentSocialMeta.Text = BuildPlaylistMetaRelative(activeSocial, RotationScheduleFilter.Social, activeRecord.Date, socialSource != activeRecord.Date);
        TxtCurrentRanked4v4Meta.Text = BuildPlaylistMetaRelative(activeRanked4v4, RotationScheduleFilter.Ranked4v4, activeRecord.Date, ranked4v4Source != activeRecord.Date);
        TxtCurrentRanked2v2Meta.Text = BuildPlaylistMetaRelative(activeRanked2v2, RotationScheduleFilter.Ranked2v2, activeRecord.Date, ranked2v2Source != activeRecord.Date);
    }

    private string BuildPlaylistMeta(string? playlistName, RotationScheduleFilter lane, DateOnly referenceDate, bool isEstimatedFromHistory = false)
    {
        if (string.IsNullOrWhiteSpace(playlistName))
            return "Not listed this week";

        var matches = _allRotationRecords
            .Where(x => x.Date < referenceDate)
            .Where(x => GetLaneValue(x, lane)?.Equals(playlistName, StringComparison.OrdinalIgnoreCase) == true)
            .OrderByDescending(x => x.Date)
            .ToList();

        var latest = matches.FirstOrDefault();
        if (latest is null)
            return "No prior appearances";

        var weeksAgo = Math.Max(0, (referenceDate.DayNumber - latest.Date.DayNumber) / 7);
        return $"Last seen {latest.Date:MMM d, yyyy}  •  {weeksAgo} weeks ago";
    }

    private static bool MatchesRotationSelection(string? value, string selectedPlaylist) =>
        !string.IsNullOrWhiteSpace(value) && value.Equals(selectedPlaylist, StringComparison.OrdinalIgnoreCase);

    private string BuildPlaylistMetaRelative(string? playlistName, RotationScheduleFilter lane, DateOnly referenceDate, bool isEstimatedFromHistory = false)
    {
        if (string.IsNullOrWhiteSpace(playlistName))
            return "Not listed this week";

        var latest = _allRotationRecords
            .Where(x => x.Date < referenceDate)
            .Where(x => GetLaneValue(x, lane)?.Equals(playlistName, StringComparison.OrdinalIgnoreCase) == true)
            .OrderByDescending(x => x.Date)
            .FirstOrDefault();

        if (latest is null)
            return "No prior appearances";

        var weeksAgo = Math.Max(0, (referenceDate.DayNumber - latest.Date.DayNumber) / 7);
        return isEstimatedFromHistory
            ? $"Estimated from {latest.Date:MMM d, yyyy}  •  {weeksAgo} weeks ago"
            : $"Last seen {latest.Date:MMM d, yyyy}  •  {weeksAgo} weeks ago";
    }

    private void PopulateRotationSearchValues()
    {
        var values = _allRotationRecords
            .SelectMany(record => new[]
            {
                record.SocialPlaylist,
                record.Ranked4v4Playlist,
                record.Ranked2v2Playlist
            })
            .Where(value => !string.IsNullOrWhiteSpace(value))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(value => value, StringComparer.OrdinalIgnoreCase)
            .ToList();

        values.Insert(0, "All Playlists");
        CboScheduleSearch.ItemsSource = values;
        CboScheduleSearch.SelectedIndex = 0;
    }

    private string ResolveLaneValue(PlaylistRotationRecord record, RotationScheduleFilter lane, out DateOnly sourceDate)
    {
        var directValue = GetLaneValue(record, lane);
        if (!string.IsNullOrWhiteSpace(directValue))
        {
            sourceDate = record.Date;
            return directValue;
        }

        var fallback = _allRotationRecords
            .Where(x => x.Date <= record.Date)
            .OrderByDescending(x => x.Date)
            .Select(x => new { x.Date, Value = GetLaneValue(x, lane) })
            .FirstOrDefault(x => !string.IsNullOrWhiteSpace(x.Value));

        if (fallback is not null)
        {
            sourceDate = fallback.Date;
            return fallback.Value!;
        }

        sourceDate = record.Date;
        return "";
    }

    private static string? GetLaneValue(PlaylistRotationRecord record, RotationScheduleFilter lane) => lane switch
    {
        RotationScheduleFilter.Social => record.SocialPlaylist,
        RotationScheduleFilter.Ranked4v4 => record.Ranked4v4Playlist,
        RotationScheduleFilter.Ranked2v2 => record.Ranked2v2Playlist,
        _ => null
    };

    private bool MatchesCurrentMode(PlaylistViewSummary playlist) =>
        _mode == PlaylistMode.Social ? !playlist.IsRanked : playlist.IsRanked;

    private void ShowEmpty(string message)
    {
        TxtEmpty.Text = message;
        EmptyState.Visibility = Visibility.Visible;
        TxtPlaylistName.Text = "No playlist selected";
        TxtPlaylistSubtitle.Text = "";
        TxtPlayerCount.Text = "-";
        TxtPartySize.Text = "-";
        TxtTeamSize.Text = "-";
        TxtEntryCount.Text = "0";
        TxtWeightTotal.Text = "0";
    }

    private void HideEmpty() => EmptyState.Visibility = Visibility.Collapsed;

    private static bool ParseBool(string? value) =>
        value?.Equals("true", StringComparison.OrdinalIgnoreCase) == true;

    private static int SizeSortKey(string value) => value switch
    {
        "FIREFIGHT" => 0,
        "1V1" => 1,
        "2V2" => 2,
        "4V4" => 4,
        "6V6" => 6,
        "8V8" => 8,
        "12-PLAYER FFA" => 12,
        _ => 99
    };

    private static int GameSortKey(string game)
    {
        var index = Array.FindIndex(GameOrder, x => x.Equals(game, StringComparison.OrdinalIgnoreCase));
        return index >= 0 ? index : int.MaxValue;
    }

    private static string NormalizeRotationCell(string? value)
    {
        if (string.IsNullOrWhiteSpace(value) || value == "-")
            return "";
        return value.Trim();
    }

    private static string DisplayRotationCell(string? value) =>
        string.IsNullOrWhiteSpace(value) ? "-" : value;

    private static PlaylistRotationStatus ParseRotationStatus(string value) =>
        value.Equals("estimated", StringComparison.OrdinalIgnoreCase)
            ? PlaylistRotationStatus.Estimated
            : PlaylistRotationStatus.Confirmed;

    private static PlaylistViewSummary? ParsePlaylist(XElement playlistElement, Dictionary<string, string> mixTags, PlaylistNameResolver? names)
    {
        var id = (string?)playlistElement.Attribute("id") ?? "";
        if (string.IsNullOrWhiteSpace(id))
            return null;

        var rawName = (string?)playlistElement.Attribute("name") ?? "";
        var hopperName = (string?)playlistElement.Attribute("mpsdHopperName") ?? "";
        var statName = (string?)playlistElement.Attribute("mpsdHopperStatName") ?? "";
        var isMix = ParseBool((string?)playlistElement.Attribute("isMix"));
        var isRanked = ParseBool((string?)playlistElement.Attribute("isRanked"));
        var isDebug = ParseBool((string?)playlistElement.Attribute("isDebug"));
        var minPlayers = (string?)playlistElement.Attribute("minPlayer") ?? "";
        var maxPlayers = (string?)playlistElement.Attribute("maxPlayerCount") ?? "";
        var maxParty = (string?)playlistElement.Attribute("maxPartySize") ?? "";

        var teamSize = playlistElement
            .Descendants("Team")
            .Select(x => (string?)x.Attribute("max_size"))
            .FirstOrDefault(x => !string.IsNullOrWhiteSpace(x)) ?? "1";

        var entries = playlistElement.Elements("HopperEntry").Select(x => ParseEntry(x, names)).ToList();
        var groups = entries
            .GroupBy(x => x.TagId, StringComparer.OrdinalIgnoreCase)
            .Select(group =>
            {
                var totalWeight = group.Sum(x => x.Weight);
                foreach (var entry in group)
                    entry.WeightShare = totalWeight <= 0 ? 0 : (double)entry.Weight / totalWeight;

                var tagName = mixTags.TryGetValue(group.Key, out var display) ? display : "";
                return new PlaylistViewGroup
                {
                    TagId = group.Key,
                    DisplayName = string.IsNullOrWhiteSpace(group.Key) ? "Game types" : BuildTagDisplayName(group.Key, names?.Translate("unknown", tagName) ?? tagName),
                    TotalWeight = totalWeight,
                    Entries = group.OrderByDescending(x => x.Weight).ThenBy(x => x.MapDisplay, StringComparer.OrdinalIgnoreCase).ToList()
                };
            })
            .ToList();

        return new PlaylistViewSummary
        {
            Id = id,
            RawName = rawName,
            HopperName = hopperName,
            StatName = statName,
            IsMix = isMix,
            IsRanked = isRanked,
            IsDebug = isDebug,
            MinPlayers = minPlayers,
            MaxPlayers = maxPlayers,
            MaxPartySize = maxParty,
            TeamSize = teamSize,
            TagGroups = groups,
            Entries = entries
        };
    }

    private static PlaylistViewEntry ParseEntry(XElement entry, PlaylistNameResolver? names)
    {
        var mapId = (string?)entry.Attribute("map") ?? "";
        var gameVariant = (string?)entry.Attribute("game_variant") ?? "";
        var mapVariant = (string?)entry.Attribute("map_variant") ?? "";
        var tagId = (string?)entry.Attribute("tag") ?? "";
        var category = (string?)entry.Attribute("category") ?? "";
        var weight = int.TryParse((string?)entry.Attribute("weight"), out var parsedWeight) ? parsedWeight : 0;
        var gameKey = PlaylistNameResolver.InferGame(mapId, gameVariant);
        var insertion = (string?)entry.Attribute("insertionPoint") ?? "";
        var baseMap = names?.ResolveMap(gameKey, mapId, insertion)
            ?? new PlaylistName(PlaylistNameResolver.FormatIdentifier(mapId), mapId, "Not loaded", false);
        var mapName = names?.ResolveVariant(gameKey, mapVariant, true)
            ?? new PlaylistName(PlaylistNameResolver.FormatIdentifier(mapVariant), mapVariant, "Not loaded", false);
        var modeName = names?.ResolveVariant(gameKey, gameVariant, false)
            ?? new PlaylistName(PlaylistNameResolver.FormatIdentifier(gameVariant), gameVariant, "Not loaded", false);

        return new PlaylistViewEntry
        {
            TagId = tagId,
            Category = category,
            Weight = weight,
            MapId = mapId,
            MapDisplay = string.IsNullOrWhiteSpace(mapVariant) ? baseMap.DisplayName : mapName.DisplayName,
            BaseMapName = baseMap,
            MapVariantName = mapName,
            GameVariantName = modeName,
            InsertionPoint = insertion,
            MapVariant = mapVariant,
            GameVariant = gameVariant,
            GameKey = gameKey,
            TagDisplay = BuildTagDisplayName(tagId, "")
        };
    }

    private static string BuildTagDisplayName(string tagId, string mixTagName)
    {
        var cleaned = BeautifyToken(tagId);
        if (tagId.Equals("brSlayer", StringComparison.OrdinalIgnoreCase)) return "BR Slayer";
        if (tagId.Equals("arSlayer", StringComparison.OrdinalIgnoreCase)) return "AR Slayer";
        if (tagId.Equals("flagBomb", StringComparison.OrdinalIgnoreCase)) return "Flag and Bomb";
        if (tagId.Equals("zoneControl", StringComparison.OrdinalIgnoreCase)) return "Zone Control";
        if (tagId.Equals("assetDenial", StringComparison.OrdinalIgnoreCase)) return "Asset Denial";
        if (tagId.Equals("actionsack", StringComparison.OrdinalIgnoreCase)) return "Action Sack";
        if (tagId.Equals("snipers", StringComparison.OrdinalIgnoreCase)) return "Snipers";
        if (tagId.Equals("infection", StringComparison.OrdinalIgnoreCase)) return "Infection";
        if (!string.IsNullOrWhiteSpace(mixTagName) && !mixTagName.StartsWith("$", StringComparison.Ordinal))
            return BeautifyToken(mixTagName);
        return cleaned;
    }

    private static string BeautifyToken(string raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
            return "Unknown";

        var value = raw.Trim().Trim('$');
        value = value.Replace("GameCategory_", "", StringComparison.OrdinalIgnoreCase);
        value = value.Replace('_', ' ');
        value = Regex.Replace(value, "([a-z])([A-Z])", "$1 $2");
        value = Regex.Replace(value, @"\s+", " ").Trim();

        if (string.IsNullOrWhiteSpace(value))
            return "Unknown";

        var words = value.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(word =>
        {
            var upper = word.ToUpperInvariant();
            if (upper is "SWAT" or "BTB" or "MLG" or "FFA" or "BR" or "AR") return upper;
            return char.ToUpperInvariant(word[0]) + word[1..].ToLowerInvariant();
        });

        return string.Join(" ", words);
    }
}

public enum PlaylistMode
{
    Social,
    Ranked
}

public enum RotationScheduleFilter
{
    All,
    Social,
    Ranked4v4,
    Ranked2v2
}

public enum PlaylistRotationStatus
{
    Confirmed,
    Estimated
}

internal sealed class PlaylistRotationRecord
{
    public DateOnly Date { get; init; }
    public string SocialPlaylist { get; init; } = "";
    public string Ranked4v4Playlist { get; init; } = "";
    public string Ranked2v2Playlist { get; init; } = "";
    public PlaylistRotationStatus Status { get; init; }
    public string SourceNote { get; init; } = "";
}

internal sealed class PlaylistRotationViewRow
{
    public required PlaylistRotationRecord Source { get; init; }
    public required string DateDisplay { get; init; }
    public required string SocialDisplay { get; init; }
    public required string Ranked4v4Display { get; init; }
    public required string Ranked2v2Display { get; init; }
    public required string StatusDisplay { get; init; }
    public required Brush RowBackground { get; init; }
    public required FontWeight RowFontWeight { get; init; }

    public static PlaylistRotationViewRow? FromRecord(PlaylistRotationRecord record, DateOnly selectedDate, RotationScheduleFilter filter)
    {
        if (filter == RotationScheduleFilter.Social && string.IsNullOrWhiteSpace(record.SocialPlaylist)) return null;
        if (filter == RotationScheduleFilter.Ranked4v4 && string.IsNullOrWhiteSpace(record.Ranked4v4Playlist)) return null;
        if (filter == RotationScheduleFilter.Ranked2v2 && string.IsNullOrWhiteSpace(record.Ranked2v2Playlist)) return null;

        var isSelectedWeek = record.Date == selectedDate;
        var isCurrentWeek = record.Status == PlaylistRotationStatus.Confirmed &&
                            record.Date <= DateOnly.FromDateTime(DateTime.Today) &&
                            record.Date.AddDays(7) > DateOnly.FromDateTime(DateTime.Today);

        return new PlaylistRotationViewRow
        {
            Source = record,
            DateDisplay = record.Date.ToString("MMM d, yyyy", CultureInfo.InvariantCulture),
            SocialDisplay = DisplayValue(record.SocialPlaylist, filter, RotationScheduleFilter.Social),
            Ranked4v4Display = DisplayValue(record.Ranked4v4Playlist, filter, RotationScheduleFilter.Ranked4v4),
            Ranked2v2Display = DisplayValue(record.Ranked2v2Playlist, filter, RotationScheduleFilter.Ranked2v2),
            StatusDisplay = record.Status == PlaylistRotationStatus.Estimated ? "Estimated" : isCurrentWeek ? "Current" : "Confirmed",
            RowBackground = BuildBackground(record.Status, isCurrentWeek, isSelectedWeek),
            RowFontWeight = isCurrentWeek || isSelectedWeek ? FontWeights.SemiBold : FontWeights.Normal
        };
    }

    private static string DisplayValue(string value, RotationScheduleFilter activeFilter, RotationScheduleFilter lane) =>
        activeFilter != RotationScheduleFilter.All && activeFilter != lane ? "—" : string.IsNullOrWhiteSpace(value) ? "-" : value;

    private static Brush BuildBackground(PlaylistRotationStatus status, bool isCurrentWeek, bool isSelectedWeek)
    {
        if (isSelectedWeek)
            return new SolidColorBrush(Color.FromArgb(0x22, 0x00, 0xC8, 0xFF));
        if (isCurrentWeek)
            return new SolidColorBrush(Color.FromArgb(0x16, 0x00, 0xC8, 0xFF));
        if (status == PlaylistRotationStatus.Estimated)
            return new SolidColorBrush(Color.FromArgb(0x08, 0xFF, 0xFF, 0xFF));
        return Brushes.Transparent;
    }
}

internal sealed class PlaylistViewSummary
{
    public string Id { get; init; } = "";
    public string RawName { get; init; } = "";
    public string HopperName { get; init; } = "";
    public string StatName { get; init; } = "";
    public bool IsMix { get; init; }
    public bool IsRanked { get; init; }
    public bool IsDebug { get; init; }
    public string MinPlayers { get; init; } = "";
    public string MaxPlayers { get; init; } = "";
    public string MaxPartySize { get; init; } = "";
    public string TeamSize { get; init; } = "";
    public List<PlaylistViewGroup> TagGroups { get; init; } = new();
    public List<PlaylistViewEntry> Entries { get; init; } = new();

    public string ModeLabel => IsRanked ? "Ranked" : "Social";
    public string EffectivePlayerCount => !string.IsNullOrWhiteSpace(MaxPlayers) ? MaxPlayers : MinPlayers;
    public string PlayerSummary => $"{MinPlayers}-{MaxPlayers} players  •  party up to {MaxPartySize}";
    public string TeamSizeDisplay => TeamSize == "1" ? "FFA" : $"Teams of {TeamSize}";

    public string SizeLabel
    {
        get
        {
            if (Entries.Any(x => x.CategoryDisplay.Equals("Firefight", StringComparison.OrdinalIgnoreCase)))
                return "FIREFIGHT";

            if (EffectivePlayerCount == "2" && TeamSize == "1")
                return "1V1";

            if (IsRanked && int.TryParse(EffectivePlayerCount, out var rankedPlayers))
            {
                if (rankedPlayers <= 4) return "2V2";
                if (rankedPlayers <= 8) return "4V4";
                if (rankedPlayers <= 12) return "6V6";
                if (rankedPlayers <= 16) return "8V8";
            }

            if (EffectivePlayerCount == "4" && TeamSize == "2")
                return "2V2";

            if (EffectivePlayerCount == "8" && TeamSize == "4")
                return "4V4";

            if (EffectivePlayerCount == "12" && TeamSize == "1")
                return "12-PLAYER FFA";

            if (EffectivePlayerCount == "16" && TeamSize == "8")
                return "8V8";

            return $"{EffectivePlayerCount}-PLAYER";
        }
    }

    public string SelectionName
    {
        get
        {
            if (HopperName.Equals("Cascade12PFFAMix", StringComparison.OrdinalIgnoreCase))
                return "Infection";
            if (StatName.Equals("h4SquadBattle0", StringComparison.OrdinalIgnoreCase)
                || HopperName.Equals("Cascade12PTeamRanked", StringComparison.OrdinalIgnoreCase))
                return "Halo 4 Squad Battle";
            if (IsRanked && StatName.Equals("h3RankedTeamSlayer0", StringComparison.OrdinalIgnoreCase))
                return "H3 Team Slayer";
            if (IsRanked && StatName.Equals("h3HardcoreDoubles1", StringComparison.OrdinalIgnoreCase))
                return "H3 Hardcore Doubles";
            if (IsRanked && StatName.Equals("h3TeamDoubles0", StringComparison.OrdinalIgnoreCase))
                return "H3 Team Doubles";
            if (IsRanked && StatName.Equals("HCERankedDoubles1", StringComparison.OrdinalIgnoreCase))
                return "HCE Hardcore Doubles";
            if (IsRanked && StatName.Equals("h2aRankedHardcore1", StringComparison.OrdinalIgnoreCase))
                return "H2A Team Hardcore";
            if (IsRanked && StatName.Equals("hrRankedTeamSlayer0", StringComparison.OrdinalIgnoreCase))
                return "Halo Reach Team Slayer";
            if (IsRanked && StatName.Equals("h3RankedHardcore0", StringComparison.OrdinalIgnoreCase))
                return "H3 Team Hardcore";
            if (!IsRanked && HopperName.Equals("Cascade8PTeamMix", StringComparison.OrdinalIgnoreCase))
                return "Social 4v4 Composer";
            if (!IsRanked && HopperName.Equals("Cascade16PTeamMix", StringComparison.OrdinalIgnoreCase))
                return "Social 8v8 Composer";
            if (!IsRanked && StatName.Equals("FirefightDoubles", StringComparison.OrdinalIgnoreCase))
                return "Firefight Doubles";
            if (!IsRanked && StatName.Equals("hrFirefightDoubles0", StringComparison.OrdinalIgnoreCase))
                return "Halo Reach Firefight Doubles";
            if (!IsRanked && StatName.Equals("odstFirefightDoubles0", StringComparison.OrdinalIgnoreCase))
                return "ODST Firefight Doubles";
            if (!string.IsNullOrWhiteSpace(StatName))
                return BeautifyName(StatName);
            if (!string.IsNullOrWhiteSpace(HopperName))
                return BeautifyName(HopperName);
            if (!string.IsNullOrWhiteSpace(Id))
                return BeautifyName(Id);
            return BeautifyName(RawName);
        }
    }

    private static string BeautifyName(string raw)
    {
        var value = raw.Replace('_', ' ');
        value = Regex.Replace(value, "([a-z])([A-Z])", "$1 $2");
        value = Regex.Replace(value, @"\d+$", "");
        value = Regex.Replace(value, @"\s+", " ").Trim();
        return value;
    }

    public override string ToString() => SelectionName;
}

public sealed record MatchmakingHopperDefinition(
    string HopperName,
    string DisplayName,
    string Mode,
    string Size);

internal sealed class PlaylistViewGroup : INotifyPropertyChanged
{
    public string TagId { get; init; } = "";
    public string DisplayName { get; init; } = "";
    public int TotalWeight { get; init; }
    public int TotalPlaylistWeight { get; set; }
    public bool IsExpanded { get; set; }
    public List<PlaylistViewEntry> Entries { get; init; } = new();
    public int TotalEntryCount { get; init; }
    public string HeaderSummary => TotalEntryCount > Entries.Count
        ? $"{Entries.Count:N0} of {TotalEntryCount:N0} entries · {TotalWeight:N0} group weight"
        : $"{Entries.Count:N0} entries · {TotalWeight:N0} total weight";
    public string HeaderWeightDisplay => TotalPlaylistWeight <= 0
        ? "0.0%"
        : $"{(double)TotalWeight / TotalPlaylistWeight * 100:F1}%";
    private PlaylistViewEntry? _selectedEntry;
    public PlaylistViewEntry? SelectedEntry
    {
        get => _selectedEntry;
        set { if (_selectedEntry == value) return; _selectedEntry = value; PropertyChanged?.Invoke(this, new(nameof(SelectedEntry))); }
    }
    public event PropertyChangedEventHandler? PropertyChanged;
}

internal sealed class PlaylistViewEntry
{
    public string TagId { get; init; } = "";
    public string TagDisplay { get; init; } = "";
    public string Category { get; init; } = "";
    public int Weight { get; init; }
    public string MapId { get; init; } = "";
    public string MapDisplay { get; init; } = "";
    public string MapVariant { get; init; } = "";
    public string GameVariant { get; init; } = "";
    public string GameKey { get; init; } = "";
    public string InsertionPoint { get; init; } = "";
    public PlaylistName BaseMapName { get; init; } = new("Unknown", "", "Not loaded", false);
    public PlaylistName MapVariantName { get; init; } = new("Unknown", "", "Not loaded", false);
    public PlaylistName GameVariantName { get; init; } = new("Unknown", "", "Not loaded", false);
    public double WeightShare { get; set; }

    public string WeightShareDisplay => $"{WeightShare * 100:F1}%";
    public string GameTypeDisplay => GameVariantName.DisplayName;
    public string WeightDisplay => $"wt. {Weight:N0}";
    public string MapContext => string.IsNullOrWhiteSpace(MapVariant) ? "No map variant specified" : $"Base: {BaseMapName.DisplayName}";
    public string GameNameStatus => GameVariantName.IsResolved ? $"{CategoryDisplay} category" : $"{CategoryDisplay} · name fallback";
    public string MapNameStatus => (!BaseMapName.IsResolved || (!string.IsNullOrWhiteSpace(MapVariant) && !MapVariantName.IsResolved))
        ? $"{MapContext} · name fallback" : MapContext;
    public bool HasNameFallback => !BaseMapName.IsResolved || !GameVariantName.IsResolved
        || (!string.IsNullOrWhiteSpace(MapVariant) && !MapVariantName.IsResolved);
    public string DetailHeading => $"{GameTypeDisplay} · {MapDisplay}";
    public string DetailStatus => HasNameFallback ? "Includes a name fallback" : "Names resolved from MCC files";
    public string MapTitleDetail => string.IsNullOrWhiteSpace(MapVariant) ? BaseMapName.OriginalTitle : MapVariantName.OriginalTitle;
    public string MapSourceDetail => string.IsNullOrWhiteSpace(MapVariant) ? BaseMapName.Source : MapVariantName.Source;
    public string MapIdDetail => string.IsNullOrWhiteSpace(InsertionPoint) ? MapId : $"{MapId} · insertion {InsertionPoint}";
    public string CategoryDisplay => Category.Replace("GameCategory_", "", StringComparison.OrdinalIgnoreCase) switch
    {
        "CTF" => "Capture the Flag", "KOTH" => "King of the Hill", "" => "Unspecified", var category => category
    };

    private string? _searchText;
    public bool MatchesSearch(IReadOnlyList<string> terms, string groupName)
    {
        if (terms.Count == 0) return true;
        _searchText ??= string.Join(" ", GameTypeDisplay, MapDisplay, BaseMapName.DisplayName,
            GameDisplay, CategoryDisplay, GameVariant, MapVariant, MapId,
            GameVariantName.OriginalTitle, MapVariantName.OriginalTitle);
        return terms.All(term => _searchText.Contains(term, StringComparison.OrdinalIgnoreCase)
            || groupName.Contains(term, StringComparison.OrdinalIgnoreCase));
    }

    public string GameDisplay => GameKey switch
    {
        "halo1" => "Halo CE",
        "halo2" => "Halo 2",
        "halo2a" => "Halo 2A",
        "halo3" => "Halo 3",
        "halo3odst" => "Halo 3: ODST",
        "halo4" => "Halo 4",
        "haloreach" => "Halo: Reach",
        _ => "Unknown"
    };

    public SolidColorBrush GameBrush => GameKey switch
    {
        "halo1" => new SolidColorBrush(Color.FromRgb(0x73, 0xD9, 0x8C)),
        "halo2" => new SolidColorBrush(Color.FromRgb(0xFF, 0xB8, 0x4D)),
        "halo2a" => new SolidColorBrush(Color.FromRgb(0x39, 0xD0, 0xC8)),
        "halo3" => new SolidColorBrush(Color.FromRgb(0x58, 0xA6, 0xFF)),
        "halo3odst" => new SolidColorBrush(Color.FromRgb(0xD2, 0x99, 0x22)),
        "halo4" => new SolidColorBrush(Color.FromRgb(0xF8, 0x51, 0x49)),
        "haloreach" => new SolidColorBrush(Color.FromRgb(0xBC, 0x8C, 0xF9)),
        _ => new SolidColorBrush(Color.FromRgb(0x7D, 0x85, 0x90))
    };
}
