using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace HaloToolbox;

// Lobby scout: while a matchmaking search is running, covers the game's player
// list with the Toolbox's own list showing each player's squad, best server,
// K/D and MMR.
public partial class GameNetworkStatsOverlayWindow
{
    // MCC draws its player list in different places and with different row
    // spacing depending on whether the roster panel is focused and whether
    // players have been found yet, so matching it row for row is not possible.
    // Instead one opaque panel covers the area the list can occupy in any of
    // those states (below the local player's nameplate), measured on 2000x1125
    // captures of the game's client area: x 1398-1981, y 141-505.
    private const double LobbyDesignWidth = 583;
    private const double LobbyDesignHeight = 364;
    private const double LobbyRowHeight = 47;
    private const double LobbyRowPitch = 51.8;
    private const double LobbyFirstRowTop = 4;
    private const int LobbyRowCount = 7;
    private static readonly Point LobbyDefaultOffset = new(1398.0 / 2000, 141.0 / 1125);
    private static readonly Size LobbyDefaultSize = new(LobbyDesignWidth / 2000, LobbyDesignHeight / 1125);

    // Fallback for when neither a cancel nor a connect is seen: drop the panel
    // once the roster has gone quiet.
    private static readonly TimeSpan LobbyQuietHold = TimeSpan.FromMinutes(5);

    private static readonly ObsLobbyPlayer[] LobbySamplePlayers =
    [
        new("s1", "Sample Player", "", "North Central Us", "1.40", "95.5", false, true),
        new("s2", "Squad Mate One", "S1", "North Europe", "0.83", "34.8", false, false),
        new("s3", "Squad Mate Two", "S1", "", "—", "34.8", false, false),
        new("s4", "Another Player", "", "East Us", "—", "97.5", false, false),
        new("s5", "Fifth Player", "", "East Us", "1.05", "84.6", false, false)
    ];

    private readonly List<string> _lobbyJoinOrder = [];
    // Players already known when the current search began: left over from an
    // earlier lobby, so not part of this one unless they are seen again.
    private readonly HashSet<string> _lobbyStaleXuids = new(StringComparer.OrdinalIgnoreCase);
    private DateTime _lobbyLastJoinUtc = DateTime.MinValue;
    private string _lobbyRenderKey = "";
    private int _lobbySearchId;
    // Set once the game starts exchanging traffic with the match server; the
    // panel then stays away until the next search.
    private bool _lobbyDismissed;

    private void ApplyLobbyDefaultPlacement()
    {
        if (_component != "lobby" || _manualOffset.HasValue)
            return;

        _manualOffset = LobbyDefaultOffset;
        _manualSize = LobbyDefaultSize;
        _manualPlacementIsRelative = true;
    }

    private void RenderLobby(ObsOverlaySnapshot snapshot)
    {
        IReadOnlyList<ObsLobbyPlayer> players;
        bool visible;
        if (_moveMode)
        {
            // Sample rows give the user something to line up with the game's list.
            players = LobbySamplePlayers;
            visible = true;
        }
        else
        {
            var others = (snapshot.LobbyPlayers ?? [])
                .Where(player => !player.IsMe && !string.IsNullOrWhiteSpace(player.Xuid))
                .ToList();

            if (snapshot.LobbySearchId != _lobbySearchId)
            {
                // A new search: whoever is already listed belongs to an old lobby.
                _lobbySearchId = snapshot.LobbySearchId;
                _lobbyStaleXuids.Clear();
                foreach (var player in others)
                    _lobbyStaleXuids.Add(player.Xuid);
                _lobbyJoinOrder.Clear();
                _lobbyDismissed = false;
            }

            _lobbyStaleXuids.RemoveWhere(xuid =>
                !others.Any(player => player.Xuid.Equals(xuid, StringComparison.OrdinalIgnoreCase)));
            others.RemoveAll(player => _lobbyStaleXuids.Contains(player.Xuid));

            players = OrderLobbyPlayersByJoin(others);
            if (snapshot.LobbyGameConnected)
                _lobbyDismissed = true;

            visible = snapshot.ShowLobbyScout &&
                !_lobbyDismissed &&
                players.Count > 0 &&
                DateTime.UtcNow - _lobbyLastJoinUtc < LobbyQuietHold;
        }

        LobbyPanel.Visibility = visible ? Visibility.Visible : Visibility.Collapsed;
        if (!visible)
        {
            if (_lobbyRenderKey.Length > 0)
            {
                LobbyCanvas.Children.Clear();
                _lobbyRenderKey = "";
            }
            return;
        }

        string renderKey = string.Join("|", players.Select(player =>
            $"{player.Xuid},{player.Gamertag},{player.SquadLabel},{player.BestServer},{player.Kd},{player.SkillPercentile},{player.IsHomeServer}"));
        if (renderKey == _lobbyRenderKey)
            return;

        _lobbyRenderKey = renderKey;
        LobbyCanvas.Children.Clear();
        for (int i = 0; i < LobbyRowCount; i++)
        {
            var row = i < players.Count ? BuildLobbyRow(players[i]) : BuildLobbyEmptyRow();
            Canvas.SetTop(row, LobbyFirstRowTop + i * LobbyRowPitch);
            LobbyCanvas.Children.Add(row);
        }
    }

    private List<ObsLobbyPlayer> OrderLobbyPlayersByJoin(List<ObsLobbyPlayer> players)
    {
        var present = players
            .GroupBy(player => player.Xuid, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => group.First(), StringComparer.OrdinalIgnoreCase);

        _lobbyJoinOrder.RemoveAll(xuid => !present.ContainsKey(xuid));
        foreach (var player in players)
        {
            if (_lobbyJoinOrder.Contains(player.Xuid, StringComparer.OrdinalIgnoreCase))
                continue;

            _lobbyJoinOrder.Add(player.Xuid);
            _lobbyLastJoinUtc = DateTime.UtcNow;
        }

        return _lobbyJoinOrder.Select(xuid => present[xuid]).ToList();
    }

    // The other overlays are placed against the game's outer window rect, which
    // their saved positions depend on. This panel has to land on exact pixels
    // of the game's picture, so it uses the client area instead, which excludes
    // any title bar and borders.
    private bool GetGameRect(IntPtr hwnd, out WindowRect rect)
    {
        if (_component == "lobby" &&
            GetClientRect(hwnd, out var client) &&
            client.Right > 0 && client.Bottom > 0)
        {
            var origin = new NativePoint();
            if (ClientToScreen(hwnd, ref origin))
            {
                rect = new WindowRect
                {
                    Left = origin.X,
                    Top = origin.Y,
                    Right = origin.X + client.Right,
                    Bottom = origin.Y + client.Bottom
                };
                return true;
            }
        }

        return GetWindowRect(hwnd, out rect);
    }

    [DllImport("user32.dll")]
    private static extern bool GetClientRect(IntPtr hWnd, out WindowRect rect);

    [DllImport("user32.dll")]
    private static extern bool ClientToScreen(IntPtr hWnd, ref NativePoint point);

    [StructLayout(LayoutKind.Sequential)]
    private struct NativePoint
    {
        public int X;
        public int Y;
    }

    private static FrameworkElement BuildLobbyEmptyRow() => new Border
    {
        Width = LobbyDesignWidth,
        Height = LobbyRowHeight,
        Background = Brush("#1A2530"),
        Child = new TextBlock
        {
            Text = "SEARCHING FOR PLAYERS",
            Foreground = Brush("#5F7386"),
            FontFamily = new FontFamily("Segoe UI"),
            FontSize = 16,
            Margin = new Thickness(14, 0, 0, 0),
            VerticalAlignment = VerticalAlignment.Center
        }
    };

    private static FrameworkElement BuildLobbyRow(ObsLobbyPlayer player)
    {
        var grid = new Grid { Margin = new Thickness(14, 0, 12, 0) };
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(44) });
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(168) });
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(56) });
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(62) });

        grid.Children.Add(new TextBlock
        {
            Text = player.Gamertag,
            Foreground = Brush("#E8EEF3"),
            FontFamily = new FontFamily("Segoe UI"),
            FontSize = 19,
            TextTrimming = TextTrimming.CharacterEllipsis,
            VerticalAlignment = VerticalAlignment.Center
        });

        if (!string.IsNullOrWhiteSpace(player.SquadLabel) && player.SquadLabel != "?")
        {
            var squad = new Border
            {
                Background = Brush("#12324A"),
                Padding = new Thickness(5, 0, 5, 1),
                HorizontalAlignment = HorizontalAlignment.Left,
                VerticalAlignment = VerticalAlignment.Center,
                Child = new TextBlock
                {
                    Text = player.SquadLabel,
                    Foreground = Brush("#85B7EB"),
                    FontFamily = new FontFamily("Consolas"),
                    FontSize = 13
                }
            };
            Grid.SetColumn(squad, 1);
            grid.Children.Add(squad);
        }

        string server = FormatLobbyServer(player.BestServer);
        var serverText = new TextBlock
        {
            Text = player.IsHomeServer ? $"⌂ {server}" : server,
            Foreground = Brush(player.IsHomeServer ? "#7BE0A0" : "#9FB0C0"),
            FontFamily = new FontFamily("Segoe UI"),
            FontSize = 15,
            TextTrimming = TextTrimming.CharacterEllipsis,
            VerticalAlignment = VerticalAlignment.Center
        };
        Grid.SetColumn(serverText, 2);
        grid.Children.Add(serverText);

        double? kd = ParseLobbyNumber(player.Kd);
        var kdText = new TextBlock
        {
            Text = kd.HasValue ? kd.Value.ToString("0.00", CultureInfo.InvariantCulture) : "–",
            Foreground = Brush(kd switch
            {
                null => "#7D8FA0",
                < 1 => "#FF8A80",
                >= 2 => "#5FD08A",
                _ => "#E8EEF3"
            }),
            FontFamily = new FontFamily("Consolas"),
            FontSize = 17,
            TextAlignment = TextAlignment.Right,
            VerticalAlignment = VerticalAlignment.Center
        };
        Grid.SetColumn(kdText, 3);
        grid.Children.Add(kdText);

        double? skill = ParseLobbyNumber(player.SkillPercentile);
        var skillText = new TextBlock
        {
            Text = skill.HasValue ? skill.Value.ToString("0.#", CultureInfo.InvariantCulture) : "–",
            Foreground = Brush(skill.HasValue ? "#E8EEF3" : "#7D8FA0"),
            FontFamily = new FontFamily("Consolas"),
            FontSize = 19,
            FontWeight = FontWeights.SemiBold,
            TextAlignment = TextAlignment.Right,
            VerticalAlignment = VerticalAlignment.Center
        };
        Grid.SetColumn(skillText, 4);
        grid.Children.Add(skillText);

        var content = new Grid();
        content.Children.Add(grid);
        content.Children.Add(new Border
        {
            Background = Brush("#35B6E8"),
            Height = 4,
            Width = LobbyDesignWidth * Math.Clamp(skill ?? 0, 0, 100) / 100,
            HorizontalAlignment = HorizontalAlignment.Left,
            VerticalAlignment = VerticalAlignment.Bottom
        });

        return new Border
        {
            Width = LobbyDesignWidth,
            Height = LobbyRowHeight,
            Background = Brush("#2C3946"),
            Child = content
        };
    }

    private static double? ParseLobbyNumber(string text) =>
        double.TryParse(
            (text ?? "").Trim().TrimEnd('%'),
            NumberStyles.Float,
            CultureInfo.InvariantCulture,
            out double value) && !double.IsNaN(value)
                ? value
                : null;

    // "North Central Us" -> "North Central US"; unknown regions show as "?".
    private static string FormatLobbyServer(string server)
    {
        var words = (server ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (words.Length == 0 || words[0] is "—" or "-" or "?")
            return "?";

        if (words[^1].Length <= 2)
            words[^1] = words[^1].ToUpperInvariant();
        return string.Join(' ', words);
    }
}
