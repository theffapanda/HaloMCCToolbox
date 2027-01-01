using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Net.Http;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;

namespace HaloToolbox;

public partial class PlayerProfileView : UserControl
{
    internal enum ListKind { BlockList, Matched }

    // Xbox answers HTTP 429 when changes come too fast; wait this long, then carry on with the same player.
    private static readonly TimeSpan RateLimitWait = TimeSpan.FromSeconds(20);
    private static readonly TimeSpan BatchSpacing = TimeSpan.FromMilliseconds(300);
    private const int RateLimitRetries = 6;
    private const string BlockWarning = "Xbox also removes blocked players from your friends.";

    private readonly Func<string, Task<PlayerProfile>> _fetchAsync;
    private readonly Func<Task<IReadOnlyList<BlockedPlayer>>> _fetchBlockListAsync;
    /// <summary>Blocks (true) or unblocks (false) one player on Xbox.</summary>
    private readonly Func<BlockedPlayer, bool, Task> _setBlockedAsync;
    /// <summary>Everyone the Toolbox has seen in this user's matchmaking lobbies.</summary>
    private readonly Func<IReadOnlyList<MatchedPlayer>> _getMatchedPlayers;

    private PlayerProfile? _profile;
    /// <summary>Whether this view has blocked the profile on screen. Unknown before that, so it starts false.</summary>
    private bool _profileBlocked;
    private bool _confirmProfileBlock;

    private ListKind _listKind;
    private ObservableCollection<BlockRow> _blockRows = [];
    private ICollectionView? _blockedPlayers;
    /// <summary>The change waiting for its second, confirming click: true = block, false = unblock, null = none.</summary>
    private bool? _confirmBlock;
    /// <summary>Set while a batch of changes runs; cancelling it stops after the player in progress.</summary>
    private CancellationTokenSource? _batchStop;
    /// <summary>Whether the running batch blocks (true) or unblocks.</summary>
    private bool _batchBlocks;
    private bool _loading;

    public PlayerProfileView(
        Func<string, Task<PlayerProfile>> fetchAsync,
        Func<Task<IReadOnlyList<BlockedPlayer>>> fetchBlockListAsync,
        Func<BlockedPlayer, bool, Task> setBlockedAsync,
        Func<IReadOnlyList<MatchedPlayer>> getMatchedPlayers)
    {
        InitializeComponent();
        _fetchAsync = fetchAsync;
        _fetchBlockListAsync = fetchBlockListAsync;
        _setBlockedAsync = setBlockedAsync;
        _getMatchedPlayers = getMatchedPlayers;
        Loaded += (_, _) => TargetBox.Focus();
    }

    private void TargetBox_TextChanged(object sender, TextChangedEventArgs e) => UpdateButtons();

    private void UpdateButtons()
    {
        PullButton.IsEnabled = !_loading && !string.IsNullOrWhiteSpace(TargetBox.Text);
        BlockListButton.IsEnabled = !_loading;
        MatchedButton.IsEnabled = !_loading;

        ProfileBlockButton.IsEnabled = !_loading && _profile is not null;
        ProfileBlockButton.Content = _confirmProfileBlock
            ? (_profileBlocked ? "CONFIRM UNBLOCK" : "CONFIRM BLOCK")
            : (_profileBlocked ? "UNBLOCK PLAYER" : "BLOCK PLAYER");

        bool running = _batchStop is not null;
        int toUnblock = SelectedRows(blocked: true).Count, toBlock = SelectedRows(blocked: false).Count;
        UnblockButton.IsEnabled = running ? !_batchBlocks : !_loading && toUnblock > 0;
        UnblockButton.Content = running && !_batchBlocks ? "STOP"
            : (_confirmBlock == false ? "CONFIRM UNBLOCK" : "UNBLOCK") + (toUnblock > 1 ? $" ({toUnblock:N0})" : "");
        BlockButton.IsEnabled = running ? _batchBlocks : !_loading && toBlock > 0;
        BlockButton.Content = running && _batchBlocks ? "STOP"
            : (_confirmBlock == true ? "CONFIRM BLOCK" : "BLOCK") + (toBlock > 1 ? $" ({toBlock:N0})" : "");
    }

    private async void TargetBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.Enter)
            return;
        e.Handled = true;
        await PullAsync();
    }

    private async void Pull_Click(object sender, RoutedEventArgs e) => await PullAsync();

    private async Task PullAsync()
    {
        string target = TargetBox.Text.Trim();
        if (_loading || target.Length == 0)
            return;

        StartLoading($"Pulling {target} from Halo Waypoint...");
        try
        {
            Show(await _fetchAsync(target));
        }
        catch (Exception ex)
        {
            SetStatus(ex is OperationCanceledException
                ? "Halo Waypoint took too long to answer. Try again."
                : ex.Message, "OrangeBrush");
        }
        finally
        {
            StopLoading();
        }
    }

    private void StartLoading(string status)
    {
        _loading = true;
        TargetBox.IsEnabled = false;
        _profile = null;
        _confirmProfileBlock = false;
        _confirmBlock = null;
        UpdateButtons();
        ProfilePanel.Visibility = Visibility.Collapsed;
        BlockListPanel.Visibility = Visibility.Collapsed;
        SetStatus(status, "MutedBrush");
    }

    private void StopLoading()
    {
        _loading = false;
        TargetBox.IsEnabled = true;
        UpdateButtons();
    }

    internal void Show(PlayerProfile profile)
    {
        _profile = profile;
        _profileBlocked = false;
        _confirmProfileBlock = false;
        NameText.Text = profile.ClanTag.Length > 0 ? $"{profile.Target}  [{profile.ClanTag}]" : profile.Target;
        XuidText.Text = $"XUID {profile.Xuid}";
        SkillText.Text = profile.OverallSkillRank?.ToString() ?? "—";
        KdText.Text = profile.KillDeathRatio.ToString("F2");
        KdDetailText.Text = $"{profile.Kills:N0}K / {profile.Deaths:N0}D / {profile.Assists:N0}A";
        WinText.Text = $"{profile.WinRate:F1}%";
        WinDetailText.Text = $"{profile.Wins:N0}W / {profile.Losses:N0}L";
        TimeText.Text = $"{profile.TimePlayedSeconds / 3600:N0} h";
        TimeDetailText.Text = $"{profile.Games:N0} games · {profile.Xp:N0} XP";
        RanksGrid.ItemsSource = profile.Ranks;
        RanksGrid.SelectedItem = profile.Ranks.FirstOrDefault(x => x.HasCopies);
        BlockListPanel.Visibility = Visibility.Collapsed;
        ProfilePanel.Visibility = Visibility.Visible;

        int mismatches = profile.Ranks.Count(x => x.IsMismatch);
        if (!profile.RanksLoaded)
            SetStatus("Profile loaded, but playlist ranks could not be read. Try again.", "OrangeBrush");
        else if (mismatches > 0)
            SetStatus($"{mismatches} playlist(s) have a different rank under an altered stat name. Every copy is listed under the selected playlist.", "OrangeBrush");
        else
            SetStatus("No differing rank was found in the spellings checked. This does not rule out a level lock.", "MutedBrush");
    }

    /// <summary>Blocks the player whose profile is on screen, or unblocks them again. The first click asks.</summary>
    private async void ProfileBlock_Click(object sender, RoutedEventArgs e)
    {
        if (_loading || _profile is not { } profile)
            return;
        bool block = !_profileBlocked;
        if (!_confirmProfileBlock)
        {
            _confirmProfileBlock = true;
            UpdateButtons();
            SetStatus(block
                ? $"Press CONFIRM BLOCK to block {profile.Target} on Xbox. {BlockWarning}"
                : $"Press CONFIRM UNBLOCK to take {profile.Target} off your Xbox block list.", "OrangeBrush");
            return;
        }

        _confirmProfileBlock = false;
        _loading = true;
        UpdateButtons();
        SetStatus($"{(block ? "Blocking" : "Unblocking")} {profile.Target}...", "MutedBrush");
        try
        {
            await _setBlockedAsync(new BlockedPlayer(profile.Xuid, profile.Target), block);
            _profileBlocked = block;
            SetStatus($"{profile.Target} is {(block ? "blocked" : "unblocked")}. Xbox can take a while to apply it everywhere.", "GreenBrush");
        }
        catch (Exception ex)
        {
            SetStatus(DescribeXboxFailure(ex), "OrangeBrush");
        }
        finally
        {
            _loading = false;
            UpdateButtons();
        }
    }

    private async void BlockList_Click(object sender, RoutedEventArgs e) => await LoadListAsync(ListKind.BlockList);

    private async void Matched_Click(object sender, RoutedEventArgs e) => await LoadListAsync(ListKind.Matched);

    private async Task LoadListAsync(ListKind kind)
    {
        if (_loading)
            return;

        StartLoading("Reading your block list from Xbox Live...");
        try
        {
            ShowList(kind, await _fetchBlockListAsync(), _getMatchedPlayers());
        }
        catch (Exception ex)
        {
            SetStatus(DescribeXboxFailure(ex), "OrangeBrush");
        }
        finally
        {
            StopLoading();
        }
    }

    internal void ShowList(ListKind kind, IReadOnlyList<BlockedPlayer> blocked, IReadOnlyList<MatchedPlayer> matched)
    {
        _listKind = kind;
        _confirmBlock = null;
        _blockRows = new ObservableCollection<BlockRow>(BuildRows(kind, blocked, matched));
        _blockedPlayers = CollectionViewSource.GetDefaultView(_blockRows);
        _blockedPlayers.Filter = MatchesBlockFilter;
        BlockGrid.ItemsSource = _blockedPlayers;
        ListTitleText.Text = kind == ListKind.Matched ? "MATCHED PLAYERS" : "MY BLOCK LIST";
        ProfilePanel.Visibility = Visibility.Collapsed;
        BlockListPanel.Visibility = Visibility.Visible;
        UpdateBlockCount();

        int unnamed = _blockRows.Count(x => x.Player.Gamertag.Length == 0);
        string noName = unnamed > 0 ? $" No gamertag is known for {unnamed:N0} of them." : "";
        if (_blockRows.Count == 0)
            SetStatus(kind == ListKind.Matched
                ? "No matched players recorded yet. The Toolbox records everyone in your lobby while the MCC Data Proxy is running."
                : "Your Xbox block list is empty.", "MutedBrush");
        else if (kind == ListKind.Matched)
            SetStatus("Players from your matchmaking lobbies, most recent first. Match dates are kept from this version on; earlier players show no date. " +
                $"Double-click a player to pull their profile.{noName}", "MutedBrush");
        else
            SetStatus($"Block list loaded. Double-click a player to pull their profile.{noName}", "MutedBrush");
    }

    /// <summary>The block list by name, or the matched players most recent first, each with its block state.</summary>
    internal static List<BlockRow> BuildRows(
        ListKind kind, IReadOnlyList<BlockedPlayer> blocked, IReadOnlyList<MatchedPlayer> matched)
    {
        if (kind == ListKind.BlockList)
        {
            var lastMatched = matched.Where(x => x.LastMatchedUtc is not null)
                .GroupBy(x => x.Xuid).ToDictionary(x => x.Key, x => x.First().LastMatchedUtc);
            return blocked.Select(x => new BlockRow(x, true, lastMatched.GetValueOrDefault(x.Xuid))).ToList();
        }

        var blockedXuids = blocked.Select(x => x.Xuid).ToHashSet(StringComparer.Ordinal);
        return matched.GroupBy(x => x.Xuid).Select(x => x.First())
            .OrderByDescending(x => x.LastMatchedUtc ?? DateTime.MinValue)
            .ThenBy(x => x.Gamertag.Length == 0)
            .ThenBy(x => x.Gamertag, StringComparer.OrdinalIgnoreCase)
            .Select(x => new BlockRow(new BlockedPlayer(x.Xuid, x.Gamertag), blockedXuids.Contains(x.Xuid), x.LastMatchedUtc))
            .ToList();
    }

    private bool MatchesBlockFilter(object item)
    {
        string filter = BlockFilterBox.Text.Trim();
        return filter.Length == 0 || item is BlockRow row &&
            (row.Player.Gamertag.Contains(filter, StringComparison.OrdinalIgnoreCase) || row.Xuid.Contains(filter, StringComparison.Ordinal));
    }

    private void BlockFilterBox_TextChanged(object sender, TextChangedEventArgs e)
    {
        _blockedPlayers?.Refresh();
        UpdateBlockCount();
    }

    private void UpdateBlockCount()
    {
        int shown = _blockedPlayers?.Cast<object>().Count() ?? 0;
        int blocked = _blockRows.Count(x => x.IsBlocked);
        int changed = _blockRows.Count(x => x.Changed);
        BlockCountText.Text =
            (_listKind == ListKind.Matched ? $"{_blockRows.Count:N0} matched · {blocked:N0} blocked" : $"{blocked:N0} blocked") +
            (changed > 0 ? $" · {changed:N0} changed just now" : "") +
            (shown != _blockRows.Count ? $" · {shown:N0} shown" : "") +
            " · Ctrl or Shift click to select several, Ctrl+A for all shown";
    }

    private void BlockGrid_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_batchStop is not null)
            return;
        _confirmBlock = null;
        UpdateButtons();
    }

    private async void BlockGrid_MouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (_loading || e.OriginalSource is not DependencyObject source ||
            ItemsControl.ContainerFromElement(BlockGrid, source) is not DataGridRow { Item: BlockRow row })
            return;
        TargetBox.Text = row.Player.Gamertag.Length > 0 ? row.Player.Gamertag : row.Xuid;
        await PullAsync();
    }

    private List<BlockRow> SelectedRows(bool blocked) =>
        BlockGrid.SelectedItems.OfType<BlockRow>().Where(x => x.IsBlocked == blocked).ToList();

    private async void Unblock_Click(object sender, RoutedEventArgs e) => await ChangeSelectedAsync(block: false);

    private async void Block_Click(object sender, RoutedEventArgs e) => await ChangeSelectedAsync(block: true);

    /// <summary>
    /// The first click asks, the second changes every selected player it applies to one after another,
    /// and a click while that runs stops it after the player in progress.
    /// </summary>
    private async Task ChangeSelectedAsync(bool block)
    {
        if (_batchStop is not null)
        {
            _batchStop.Cancel();
            return;
        }

        var rows = SelectedRows(blocked: !block);
        if (_loading || rows.Count == 0)
            return;
        if (_confirmBlock != block)
        {
            _confirmBlock = block;
            UpdateButtons();
            SetStatus(block
                ? $"Press CONFIRM BLOCK to block {Describe(rows)} on Xbox. {BlockWarning}"
                : $"Press CONFIRM UNBLOCK to take {Describe(rows)} off your Xbox block list.", "OrangeBrush");
            return;
        }

        await RunBatchAsync(rows, block);
    }

    private static string Describe(List<BlockRow> rows) =>
        rows.Count == 1 ? rows[0].Name : $"{rows.Count:N0} players";

    private async Task RunBatchAsync(List<BlockRow> rows, bool block)
    {
        string doing = block ? "Blocking" : "Unblocking", did = block ? "blocked" : "unblocked";
        using var stop = new CancellationTokenSource();
        _confirmBlock = null;
        _loading = true;
        _batchStop = stop;
        _batchBlocks = block;
        BlockGrid.IsEnabled = false;
        BlockFilterBox.IsEnabled = false;
        UpdateButtons();

        int done = 0;
        string? problem = null;
        try
        {
            foreach (var row in rows)
            {
                for (int attempt = 0; ; attempt++)
                {
                    SetStatus(rows.Count == 1
                        ? $"{doing} {row.Name}..."
                        : $"{doing} {row.Name} ({done + 1:N0} of {rows.Count:N0})...", "MutedBrush");
                    try
                    {
                        await _setBlockedAsync(row.Player, block);
                        break;
                    }
                    catch (HttpRequestException ex) when (
                        ex.StatusCode == System.Net.HttpStatusCode.TooManyRequests && attempt < RateLimitRetries)
                    {
                        SetStatus($"Xbox Live is limiting requests. Waiting {RateLimitWait.TotalSeconds:N0} seconds, then carrying on ({done:N0} of {rows.Count:N0} done)...", "OrangeBrush");
                        await Task.Delay(RateLimitWait, stop.Token);
                    }
                }

                row.IsBlocked = block;
                done++;
                UpdateBlockCount();
                if (done < rows.Count)
                    await Task.Delay(BatchSpacing, stop.Token);
            }
        }
        catch (OperationCanceledException) when (stop.IsCancellationRequested)
        {
            problem = "Stopped.";
        }
        catch (Exception ex)
        {
            problem = DescribeXboxFailure(ex);
        }
        finally
        {
            _batchStop = null;
            _loading = false;
            BlockGrid.IsEnabled = true;
            BlockFilterBox.IsEnabled = true;
            UpdateButtons();
        }

        if (problem is null)
            SetStatus($"{Describe(rows)} {(rows.Count == 1 ? "is" : "are")} {did}. " +
                $"They stay on this list until you reload it, so {(block ? "UNBLOCK" : "BLOCK")} can undo this.", "GreenBrush");
        else if (rows.Count == 1)
            SetStatus(problem, "OrangeBrush");
        else
            SetStatus($"{problem} {done:N0} of {rows.Count:N0} {did}; the rest are unchanged.", "OrangeBrush");
    }

    private static string DescribeXboxFailure(Exception ex) => ex switch
    {
        OperationCanceledException => "Xbox Live took too long to answer. Try again.",
        HttpRequestException { StatusCode: null } => "Xbox Live could not be reached. Check the connection and try again.",
        _ => ex.Message
    };

    private void SetStatus(string text, string brush)
    {
        StatusText.Text = text;
        StatusText.Foreground = (Brush)FindResource(brush);
    }

    private void Copy_Click(object sender, RoutedEventArgs e)
    {
        if (_profile is null)
            return;
        try
        {
            Clipboard.SetText(_profile.ToReport());
            SetStatus("Profile report copied.", "GreenBrush");
        }
        catch (System.Runtime.InteropServices.ExternalException)
        {
            SetStatus("The clipboard is in use by another program. Try again.", "OrangeBrush");
        }
    }
}

/// <summary>
/// One line of the block list or the matched players list. A player changed here stays listed, marked,
/// so the change can be undone.
/// </summary>
public sealed class BlockRow(BlockedPlayer player, bool blocked, DateTime? lastMatchedUtc) : INotifyPropertyChanged
{
    private bool _isBlocked = blocked;

    public BlockedPlayer Player { get; } = player;
    public string Name => Player.Name;
    public string Xuid => Player.Xuid;
    public string LastMatchedText => lastMatchedUtc?.ToLocalTime().ToString("yyyy-MM-dd HH:mm") ?? "—";
    /// <summary>True when this view changed the player's block state since the list was loaded.</summary>
    public bool Changed => _isBlocked != blocked;
    public string StatusText => (_isBlocked, Changed) switch
    {
        (true, false) => "Blocked",
        (true, true) => "BLOCKED NOW",
        (false, true) => "UNBLOCKED",
        _ => "Not blocked"
    };

    public bool IsBlocked
    {
        get => _isBlocked;
        set
        {
            if (_isBlocked == value)
                return;
            _isBlocked = value;
            foreach (string name in new[] { nameof(IsBlocked), nameof(Changed), nameof(StatusText) })
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
        }
    }

    public event PropertyChangedEventHandler? PropertyChanged;
}
