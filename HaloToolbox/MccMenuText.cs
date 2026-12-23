using System.Text.RegularExpressions;

namespace HaloToolbox;

/// <summary>What the Social Games screen shows, as read from a picture of it. Null parts could not be read.</summary>
/// <param name="Queue">Key of the queue with the Game Size on screen.</param>
internal sealed record MenuReading(string Preset, string? Queue)
{
    /// <param name="preset">Text beside GAME PRESET.</param>
    /// <param name="size">Text beside GAME SIZE. The moving background can garble it.</param>
    /// <param name="stats">The first three rows of PLAYLIST STATS: player count, party limit, team size.</param>
    public static MenuReading From(string preset, string size, string stats)
    {
        string? byStats = FromStats(stats), bySize = FromSize(size);
        // If both could be read they must agree: the menu may have been halfway through a change.
        string? queue = byStats is null || bySize is null || byStats == bySize ? byStats ?? bySize : null;
        return new(Letters(preset), queue);
    }

    // Player count and party limit together are different for every size, and do not depend on MCC's language.
    private static string? FromStats(string stats) => Regex.Matches(stats, @"\d+|(?<!\S)[Il|](?!\S)").Select(m => char.IsDigit(m.Value[0]) ? m.Value : "1").ToArray() is [var players, var party, _]
        ? (players, party) switch
        {
            ("2", "1") => "1v1", ("4", "2") => "2v2", ("8", "4") => "4v4", ("16", "8") => "8v8",
            ("8", "8") => "ffa", ("12", "12") => "infection", ("2", "2") => "firefight2", ("4", "4") => "firefight4", _ => null,
        } : null;

    private static string? FromSize(string size)
    {
        string text = Letters(size);
        (string Pattern, string Queue)[] sizes =
        [
            ("^[1IL]V[1IL](HEADTOHEAD)?$", "1v1"), ("^2V2(TEAM)?$", "2v2"), ("^4V4(TEAM)?$", "4v4"), ("^[8B]V[8B](TEAM)?$", "8v8"), // 8 is often read as B
            ("^[8B]PLAYERFFA$", "ffa"), ("^12PLAYERINFECTION$", "infection"), ("^2PLAYERFIREFIGHT$", "firefight2"), ("^4PLAYERFIREFIGHT$", "firefight4"),
        ];
        return sizes.FirstOrDefault(s => Regex.IsMatch(text, s.Pattern)).Queue;
    }

    internal static string Letters(string text) => new([.. text.ToUpperInvariant().Where(char.IsLetterOrDigit)]);

    // The usual preset order by queue, from findgamehopperdb-v4.xml and screenshots. Then come CUSTOM and a few featured presets,
    // and the list starts over. MCC's live list differs, so this only picks the side that is probably nearer.
    private static readonly string[] PresetOrder = ["4v4", "4v4", "4v4", "4v4", "4v4", "4v4", "2v2", "ffa", "infection", "8v8", "firefight2", "firefight4"];
    private const int CustomAt = 12, PresetCount = 15;

    public bool IsCustom => Distance(Preset, "CUSTOM") <= 1;

    public bool GoRight(DualQueue.MenuPath wanted)
    {
        int at = IsCustom ? -1 : Array.IndexOf(PresetOrder, Queue);
        int right = ((wanted.Custom ? CustomAt : Array.IndexOf(PresetOrder, wanted.Queue)) - (at < 0 ? CustomAt : at) + PresetCount) % PresetCount;
        return right <= PresetCount - right;
    }

    /// <summary>The right size, and for a size with several presets also the right one. One misread letter is allowed.</summary>
    public bool Is(DualQueue.MenuPath wanted) => Queue == wanted.Queue && IsCustom == wanted.Custom && (wanted.Preset.Length == 0 || Distance(Preset, Letters(wanted.Preset)) <= 1);

    internal static int Distance(string a, string b)
    {
        int[] row = [.. Enumerable.Range(0, b.Length + 1)];
        for (int i = 1; i <= a.Length; i++)
        {
            int corner = row[0];
            row[0] = i;
            for (int j = 1; j <= b.Length; j++)
                (corner, row[j]) = (row[j], Math.Min(Math.Min(row[j], row[j - 1]) + 1, corner + (a[i - 1] == b[j - 1] ? 0 : 1)));
        }
        return row[b.Length];
    }

    public override string ToString() => $"{(Preset.Length == 0 ? "?" : Preset)}/{Queue ?? "?"}";
}

internal enum PopupKind { None, BringParty, Idling, NotLeader }

/// <summary>The message in front of the menu, if any. Its texts are those in MCC's own EN_Global.bin.</summary>
/// <param name="OnYes">YES is clearly the highlighted button.</param>
/// <param name="ToYes">The key that moves towards YES, or null when the buttons could not be read.</param>
internal sealed record MenuPopup(PopupKind Kind, bool OnYes = false, MenuKey? ToYes = null)
{
    /// <summary>A button: the middle of its word, and how bright the picture is around it.</summary>
    internal readonly record struct Button(string Name, double X, double Y, double Light);
    private const double Clearly = 1.25;

    public static PopupKind KindOf(string text)
    {
        string letters = MenuReading.Letters(text);
        bool Has(params string[] parts) => parts.Any(letters.Contains);
        return Has("BRINGGAMESESSION", "GAMESESSIONWITHYOU", "BRINGMEMBERSOFYOUR", "BRINGTHEMEMBERSOFYOUR", "DECIDEDTOSWITCHLOBBIES") ? PopupKind.BringParty
            : Has("IDLINGPLAYERS", "UNABLETOENTERMATCHMAKINGWITH") ? PopupKind.Idling
            : Has("NOTPARTYLEADER", "ONLYTHEPARTYLEADER") ? PopupKind.NotLeader : PopupKind.None;
    }

    public static MenuPopup From(string text, IReadOnlyCollection<Button> buttons)
    {
        var kind = KindOf(text);
        var others = buttons.Where(b => b.Name != "YES").ToArray();
        if (kind != PopupKind.BringParty || others.Length == 0 || buttons.All(b => b.Name != "YES")) return new(kind);
        var yes = buttons.Last(b => b.Name == "YES");
        if (others.All(b => yes.Light > b.Light * Clearly)) return new(kind, true);
        var from = others.MaxBy(b => b.Light);
        double across = yes.X - from.X, down = yes.Y - from.Y;
        return new(kind, false, Math.Abs(across) > Math.Abs(down) ? across < 0 ? MenuKey.Left : MenuKey.Right : down < 0 ? MenuKey.Up : MenuKey.Down);
    }

    public override string ToString() => $"{Kind}/{(OnYes ? "YES" : ToYes is { } key ? $"{key} to YES" : "?")}";
}

/// <summary>Searching is MCC's FIND GAME screen. Main is the first menu (CAMPAIGNS, MULTIPLAYER, ...), which has a logo instead of a heading.</summary>
internal enum MenuPage { Unknown, Multiplayer, Social, Competitive, Searching, Main }

/// <summary>Which of MCC's menus is open and which row is highlighted. Row is empty when it could not be read.</summary>
internal sealed record MenuPlace(MenuPage Page, string Row)
{
    /// <summary>A row has the highlight bar, even if its text could not be read. False while a tile is highlighted.</summary>
    public bool OnRow { get; init; }

    public const string SocialGames = "SOCIAL GAMES", CompetitiveGames = "COMPETITIVE GAMES", Play = "PLAY", GamePreset = "GAME PRESET", GameSize = "GAME SIZE", Multiplayer = "MULTIPLAYER";
    private static readonly (string Heading, MenuPage Page)[] Pages =
        [("MULTIPLAYER", MenuPage.Multiplayer), (SocialGames, MenuPage.Social), (CompetitiveGames, MenuPage.Competitive), ("FIND GAME", MenuPage.Searching)];

    /// <summary>Rows from top to bottom. For playlists the order is only a guess: it decides which way to look first.</summary>
    private static string[] Rows(MenuPage page) => page switch
    {
        MenuPage.Main => ["CAMPAIGNS", Multiplayer, "CREATIVE", "FIREFIGHT", "OPTIONS & CAREER", "EXTRAS", "QUIT TO DESKTOP"],
        MenuPage.Multiplayer => [SocialGames, CompetitiveGames, "CUSTOM MULTIPLAYER", "CUSTOM GAME BROWSER"],
        MenuPage.Social => [Play, GamePreset, GameSize],
        MenuPage.Competitive => ["H3 Team Slayer", "H4 Squad Battle", "Halo: Reach Invasion", "H2A Team Hardcore", "H2C Team Hardcore", "H3 Team Hardcore",
            "H3 Hardcore Doubles", "H3 Team Doubles", "HCE Hardcore Doubles", "Halo: Reach Team Hardcore"],
        _ => [],
    };

    public static MenuPage PageOf(string heading)
    {
        if (Nearest(heading, Pages.Select(p => p.Heading)) is { } name) return Pages.First(p => p.Heading == name).Page;
        // The Toolbox's network overlay can stand beside the heading, and its text is then read with it ("KB'S i packe FIND GAME",
        // 2026-12-21). The heading itself is still whole in there.
        string text = MenuReading.Letters(heading);
        var inside = Pages.Where(p => text.Contains(MenuReading.Letters(p.Heading), StringComparison.Ordinal)).ToArray();
        return inside.Length == 1 ? inside[0].Page : MenuPage.Unknown;
    }
    public static MenuPlace From(MenuPage page, string row) => new(page, Nearest(row, Rows(page)) ?? "") { OnRow = true };

    /// <summary>The main menu has no heading, so it is known by its highlighted row. Null when that row is not one of its rows.</summary>
    public static MenuPlace? MainFrom(string row) => Nearest(row, Rows(MenuPage.Main)) is { } name ? new(MenuPage.Main, name) { OnRow = true } : null;
    public bool IsAbove(string wanted) => Array.IndexOf(Rows(Page), Row) < Array.IndexOf(Rows(Page), wanted);

    // Names like H2A and H2C Team Hardcore differ in one letter, so the best fit has to be clearly the best.
    private static string? Nearest(string read, IEnumerable<string> names)
    {
        string text = MenuReading.Letters(read);
        var fits = names.Select(n => (Name: n, Away: MenuReading.Distance(text, MenuReading.Letters(n)))).OrderBy(f => f.Away).ToArray();
        return fits is [var best, ..] && best.Away <= Math.Min(2, best.Name.Length / 4) && (fits.Length == 1 || fits[1].Away > best.Away) ? best.Name : null;
    }

    public override string ToString() => $"{Page}/{(Row.Length == 0 ? "?" : Row)}";
}

/// <summary>The ticked tiles on the Social Games screen, games above and game categories below. Bit 0 is the leftmost tile.</summary>
internal readonly record struct MenuTicks(int Games, int Modes)
{
    // MCC shows the tiles in the order of its own lists, without those the Game Size does not offer. Categories: MixTags in
    // findgamehopperdb-v4.xml. Checked against screenshots of 1v1, 2v2, 4v4, 8v8, infection and 2-player firefight.
    private static readonly string[] ModeOrder =
    [
        "brSlayer", "arSlayer", "flagBomb", "zoneControl", "assetDenial", "actionsack", "SWAT", "snipers", "infection", "heavies",
        "firefightHeroic", "firefightArcade", "firefightBigGuns", "firefightSnipers", "firefightSmallScoreAttack12", "firefightSmallBigGuns12",
        "firefightSmallSnipers12", "firefightFloodfight", "firefightSmallFloodfight12", "fiestaFeatured", "turkeyFeatured", "reconSlayerFeatured",
        "cexFeatured", "grifballFeatured", "shottySnipersFeatured", "escalationSlayerFeatured",
    ];

    /// <summary>
    /// The tiles that let MCC pick as many of the chosen modes as possible and no other mode, or null when that cannot be worked out.
    /// Every ticked game goes with every ticked category, so not every choice fits in one set of tiles.
    /// </summary>
    /// <param name="offered">Every mode of this queue, like "Halo3_snipers".</param>
    /// <param name="accepted">What all other players in the match accept. Empty means everything.</param>
    public static (MenuTicks Tiles, string[] Modes)? For(IReadOnlyCollection<string> offered, IReadOnlyCollection<string> chosen, IReadOnlyCollection<string> accepted)
    {
        string[] games = [.. DualQueue.Games.Select(g => g.Id).Where(g => offered.Any(m => m.StartsWith(g + "_", StringComparison.Ordinal)))];
        string[] modes = [.. offered.Select(m => m.Split('_', 2)[^1]).Distinct().OrderBy(m => Array.IndexOf(ModeOrder, m))];
        bool Possible(string game, string mode) => offered.Contains($"{game}_{mode}") && (accepted.Count == 0 || accepted.Contains($"{game}_{mode}"));
        bool Wanted(string game, string mode) => Possible(game, mode) && chosen.Contains($"{game}_{mode}");
        (MenuTicks Tiles, string[] Modes)? best = null;
        for (int set = 1; set < 1 << games.Length; set++)
        {
            string[] with = [.. games.Where((_, i) => (set >> i & 1) != 0)];
            string[] fit = [.. modes.Where(m => Array.IndexOf(ModeOrder, m) >= 0 && with.Any(g => Wanted(g, m)) && with.All(g => !Possible(g, m) || Wanted(g, m)))];
            if (with.Any(g => !fit.Any(m => Wanted(g, m)))) continue; // a tile that adds nothing
            string[] gets = [.. with.SelectMany(g => fit.Where(m => Wanted(g, m)).Select(m => $"{g}_{m}"))];
            if (gets.Length > (best?.Modes.Length ?? 0)) best = (new(set, fit.Sum(m => 1 << Array.IndexOf(modes, m))), gets);
        }
        return best;
    }

    /// <summary>The tile that is ticked in one and not in the other, or null unless it is exactly one.</summary>
    public (int Row, int Column)? OnlyChange(MenuTicks other)
    {
        int games = Games ^ other.Games, modes = Modes ^ other.Modes;
        return System.Numerics.BitOperations.PopCount((uint)games) + System.Numerics.BitOperations.PopCount((uint)modes) != 1 ? null
            : games != 0 ? (0, System.Numerics.BitOperations.TrailingZeroCount(games)) : (1, System.Numerics.BitOperations.TrailingZeroCount(modes));
    }

    public IEnumerable<(int Row, int Column)> Differences(MenuTicks other)
    {
        for (int row = 0; row < 2; row++)
            for (int column = 0, bits = row == 0 ? Games ^ other.Games : Modes ^ other.Modes; bits != 0; column++, bits >>= 1)
                if ((bits & 1) != 0) yield return (row, column);
    }

    public override string ToString() => $"games {Tiles(Games)}, categories {Tiles(Modes)}";
    private static string Tiles(int bits) => bits == 0 ? "none" : string.Join("+", Enumerable.Range(0, 31).Where(i => (bits >> i & 1) != 0).Select(i => i + 1));
}
