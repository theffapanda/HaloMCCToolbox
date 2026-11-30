using System.IO;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace HaloToolbox;

/// <summary>Kills / deaths / assists for one gamertag in one theater film.</summary>
public sealed record TheaterClipPlayerStats(
    string Gamertag,
    int Kills,
    int Deaths,
    int Assists,
    string Source,
    bool MatchFinished = true);

/// <summary>Supplies per-film stats for the toolbox gamertag (synchronous lookup for the UI).</summary>
public interface ITheaterPlayerStatsSource
{
    /// <summary>Returns null when the gamertag is unknown or did not play in this film.</summary>
    TheaterClipPlayerStats? TryGetStats(TheaterClip clip, string gamertag);
}

/// <summary>
/// Classifies a theater film as multiplayer or not from its filename, so K/D/A is only
/// shown for multiplayer matches. Heuristic, based on MCC's film naming:
///   multiplayer  asq_mglo-1_45_launch…, asq_constru…, asq_mglo-1_ca_tower…
///   campaign     asq_campaign_m60…, 010_jungle (H3), m10_crash (Reach/H4), 01a_tutorial (H2A)
///   firefight    asq_survival_…, ff87_chopperbowl (Spartan Ops), anything in ODST
/// </summary>
public static class TheaterFilmMode
{
    private static readonly Regex MgloPrefix = new(@"^mglo-?\d+_", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex NonMultiplayer = new(
        @"^(campaign|survival|firefight|spops|coop_|ff\d|ff_|m\d{2,3}(_|$))",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex Halo3CampaignLevel = new(@"^\d{3}[a-z]?_", RegexOptions.Compiled);  // 010_jungle
    private static readonly Regex Halo2CampaignLevel = new(@"^\d{2}[a-c]_", RegexOptions.Compiled);   // 01a_tutorial

    public static bool IsMultiplayer(string gameKey, string fileName)
    {
        if (gameKey == "Halo3ODST") return false; // ODST has no multiplayer; its films are campaign / firefight

        string s = Path.GetFileNameWithoutExtension(fileName);
        if (s.StartsWith("asq_", StringComparison.OrdinalIgnoreCase)) s = s[4..];
        s = MgloPrefix.Replace(s, "");

        if (NonMultiplayer.IsMatch(s)) return false;
        if (gameKey == "Halo3"  && Halo3CampaignLevel.IsMatch(s)) return false;
        if (gameKey == "Halo2A" && Halo2CampaignLevel.IsMatch(s)) return false;
        return true;
    }
}

/// <summary>A film the matcher should try to resolve (snapshot taken on the UI thread).</summary>
public sealed record TheaterFilmRef(string ClipKey, string GameKey, DateTime RecordedAt, string FilePath = "");

public enum TheaterStatsRefreshStatus { Ok, NoGamertag, NoToken, TokenExpired, Failed }

public sealed record TheaterStatsRefreshResult(TheaterStatsRefreshStatus Status, int NewlyMatched, string Detail = "");

/// <summary>
/// Real K/D/A for theater films.
///
/// Sources, in order:
///   1. The film itself, offline and without sign-in. Halo 3: the replicated statborg scoreboard
///      (<see cref="Halo3FilmStatsReader"/>), for every player. Reach / Halo 4 / H2A: kill, death
///      and assist incidents (<see cref="OtherFilmStatsReader"/>), for the player who saved the film.
///   2. MCC's latest local carnage report (MCC only keeps the newest one)
///   3. Halo Waypoint MCC match history (latest 100 matches, needs the token)
///
/// Sources 2 and 3 are matched by game and start time: a film's header timestamp is the match
/// START (carnage report write time minus seconds played lands on it).
///
/// Results are saved to theater-stats.json, so each film is decoded or matched once.
/// </summary>
public sealed class TheaterPlayerStatsService : ITheaterPlayerStatsSource
{
    private const int MaxWaypointPages = 5;                                   // 5 × 20 = 100 matches
    private static readonly TimeSpan MatchTolerance = TimeSpan.FromSeconds(180);
    private static readonly TimeSpan CalibrationTolerance = TimeSpan.FromSeconds(120);

    private readonly string StorePath;
    private readonly string CarnageFolder;
    private readonly Func<string> _tokenProvider;
    private readonly Func<string, string, CancellationToken, Task<List<MatchHistoryData>>> _fetchHistory;

    private readonly Func<string> _mccRoot;
    private readonly object _lock = new();
    private Dictionary<string, StoredFilmStats> _store = new(StringComparer.OrdinalIgnoreCase);

    public TheaterPlayerStatsService() : this(null, null, null, null) { }

    /// <summary>Test seam: override store path, carnage folder, token and Waypoint fetch.</summary>
    internal TheaterPlayerStatsService(
        string? storePath,
        string? carnageFolder,
        Func<string>? tokenProvider,
        Func<string, string, CancellationToken, Task<List<MatchHistoryData>>>? fetchHistory,
        Func<string>? mccRootProvider = null)
    {
        _mccRoot = mccRootProvider ?? App.LoadMccInstallationPath;
        StorePath = storePath ?? Path.Combine(App.ToolboxDataRoot, "theater-stats.json");
        CarnageFolder = carnageFolder ?? Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "AppData", "LocalLow", "MCC", "Temporary");
        _tokenProvider = tokenProvider ?? ReadWaypointToken;
        _fetchHistory = fetchHistory ?? FetchWaypointHistoryAsync;
        Load();
    }

    // ── Lookup ────────────────────────────────────────────────────────────────

    public TheaterClipPlayerStats? TryGetStats(TheaterClip clip, string gamertag)
    {
        if (string.IsNullOrWhiteSpace(gamertag)) return null;
        lock (_lock)
        {
            return _store.TryGetValue(StoreKey(gamertag, $"{clip.GameKey}:{clip.FileName}"), out var s) && !s.NotInFilm
                ? new TheaterClipPlayerStats(s.Gamertag, s.Kills, s.Deaths, s.Assists, s.Source, s.Finalized)
                : null;
        }
    }

    /// <summary>True when the film needs no more work: stats found, or decoded and the player is not in it.</summary>
    public bool HasStats(string gamertag, string clipKey)
    {
        lock (_lock) return _store.ContainsKey(StoreKey(gamertag, clipKey));
    }

    /// <summary>True when the film was decoded and this gamertag is not in its roster.</summary>
    public bool IsNotInFilm(string gamertag, string clipKey)
    {
        lock (_lock) return _store.TryGetValue(StoreKey(gamertag, clipKey), out var s) && s.NotInFilm;
    }

    // Films whose decode threw this session; they fall through to the other sources.
    private readonly HashSet<string> _undecodable = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>True when the player is in the film but someone else saved it (Reach / Halo 4 / H2A
    /// films only carry the recording player's full stats).</summary>
    public bool IsSavedByOtherPlayer(string gamertag, string clipKey)
    {
        lock (_lock) return _savedByOther.Contains(StoreKey(gamertag, clipKey));
    }

    private readonly HashSet<string> _savedByOther = new(StringComparer.OrdinalIgnoreCase);

    private static bool IsOtherFilmTitle(string gameKey) => gameKey is "HaloReach" or "Halo4" or "Halo2A";

    /// <summary>Reads stats from the films themselves. Returns how many films were resolved.</summary>
    private int ReadFromFilms(string gamertag, List<TheaterFilmRef> films, CancellationToken ct)
    {
        int resolved = 0;
        string? mccRoot = null;
        foreach (var film in films)
        {
            ct.ThrowIfCancellationRequested();
            if (film.FilePath.Length == 0 || _undecodable.Contains(film.FilePath)) continue;
            if (IsOtherFilmTitle(film.GameKey))
            {
                mccRoot ??= _mccRoot();
                if (ReadOtherTitleFilm(gamertag, film, mccRoot)) resolved++;
                continue;
            }
            if (film.GameKey != "Halo3") continue;

            Halo3FilmStatsReader.FilmStats? stats;
            try { stats = File.Exists(film.FilePath) ? Halo3FilmStatsReader.TryRead(film.FilePath) : null; }
            catch (IOException) { continue; }                 // locked mid-write; try next refresh
            catch { _undecodable.Add(film.FilePath); continue; }
            if (stats is null) { _undecodable.Add(film.FilePath); continue; }

            var me = stats.Players.FirstOrDefault(p =>
                string.Equals(p.Gamertag.Trim(), gamertag, StringComparison.OrdinalIgnoreCase));
            lock (_lock)
            {
                _store[StoreKey(gamertag, film.ClipKey)] = me is null
                    ? new StoredFilmStats { Gamertag = gamertag, NotInFilm = true, Source = FilmSource }
                    : new StoredFilmStats
                    {
                        Gamertag = me.Gamertag,
                        Kills = me.Kills,
                        Deaths = me.Deaths,
                        Assists = me.Assists,
                        Source = FilmSource,
                        Finalized = stats.Finalized,
                        MatchStart = film.RecordedAt,
                    };
            }
            resolved++;
        }
        return resolved;
    }

    /// <summary>Reach / Halo 4 / H2A: incident counts for the player who saved the film.</summary>
    private bool ReadOtherTitleFilm(string gamertag, TheaterFilmRef film, string mccRoot)
    {
        string key = StoreKey(gamertag, film.ClipKey);
        lock (_lock) if (_savedByOther.Contains(key)) return false;

        OtherFilmStatsReader.FilmStats? stats;
        try { stats = File.Exists(film.FilePath) ? OtherFilmStatsReader.TryRead(film.FilePath, mccRoot) : null; }
        catch (IOException) { return false; }                // locked mid-write; try next refresh
        catch { _undecodable.Add(film.FilePath); return false; }
        if (stats is null) { _undecodable.Add(film.FilePath); return false; }

        bool Is(string name) => string.Equals(name.Trim(), gamertag, StringComparison.OrdinalIgnoreCase);
        lock (_lock)
        {
            if (Is(stats.Recorder.Gamertag))
            {
                _store[key] = new StoredFilmStats
                {
                    Gamertag = stats.Recorder.Gamertag,
                    Kills = stats.Kills,
                    Deaths = stats.Deaths,
                    Assists = stats.Assists,
                    Source = FilmSource,
                    Finalized = stats.Finished,
                    MatchStart = film.RecordedAt,
                };
                return true;
            }
            if (stats.Roster.Any(p => Is(p.Gamertag)))
            {
                // In the match, but the film only has the saver's full stats: leave it to the
                // carnage report / Waypoint.
                _savedByOther.Add(key);
                return false;
            }
            _store[key] = new StoredFilmStats { Gamertag = gamertag, NotInFilm = true, Source = FilmSource };
            return true;
        }
    }

    private const string FilmSource = "the theater film";

    // ── Refresh (background) ──────────────────────────────────────────────────

    public async Task<TheaterStatsRefreshResult> RefreshAsync(
        string gamertag, IReadOnlyList<TheaterFilmRef> films, CancellationToken ct)
    {
        gamertag = gamertag.Trim();
        if (gamertag.Length == 0) return new(TheaterStatsRefreshStatus.NoGamertag, 0);

        var pending = films.Where(f => !HasStats(gamertag, f.ClipKey)).ToList();

        // 1. The films themselves (Halo 3): offline, exact, no sign-in.
        int matched = ReadFromFilms(gamertag, pending, ct);
        pending = pending.Where(f => !HasStats(gamertag, f.ClipKey)).ToList();
        if (pending.Count == 0)
        {
            Save();
            return new(TheaterStatsRefreshStatus.Ok, matched);
        }

        // 2. Local carnage report: no network, other titles and custom games.
        var carnage = ReadLatestCarnageMatch(gamertag);
        matched += carnage is null ? 0 : Assign(gamertag, pending, new[] { carnage });

        // 3. Waypoint match history, only for films the above could not resolve.
        string token = _tokenProvider();
        if (token.Length == 0)
        {
            Save();
            return new(TheaterStatsRefreshStatus.NoToken, matched);
        }

        pending = pending.Where(f => !HasStats(gamertag, f.ClipKey)).ToList();
        if (pending.Count == 0)
        {
            Save();
            return new(TheaterStatsRefreshStatus.Ok, matched);
        }

        List<MatchHistoryData> history;
        try
        {
            history = await _fetchHistory(gamertag, token, ct).ConfigureAwait(false);
        }
        catch (UnauthorizedAccessException)
        {
            Save();
            return new(TheaterStatsRefreshStatus.TokenExpired, matched);
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex)
        {
            Save();
            return new(TheaterStatsRefreshStatus.Failed, matched, ex.Message);
        }

        // Waypoint's datePlayed may be the match start or end; decide from the data itself by
        // seeing which reading lines up with more of this player's film timestamps.
        bool datePlayedIsStart = CalibrateDatePlayedIsStart(history, films);
        var candidates = history
            .Where(m => m.DatePlayed != DateTime.MinValue)
            .Select(m => new MatchCandidate(
                Start: datePlayedIsStart ? m.DatePlayed : m.DatePlayed.AddSeconds(-m.DurationSeconds),
                GameKey: GameKeyFromWaypointTitle(m.HaloTitleId),
                Kills: (int)m.Kills, Deaths: (int)m.Deaths, Assists: (int)m.Assists,
                Source: "Halo Waypoint match history"))
            .ToList();

        matched += Assign(gamertag, pending, candidates);
        Save();
        return new(TheaterStatsRefreshStatus.Ok, matched);
    }

    private sealed record MatchCandidate(DateTime Start, string? GameKey, int Kills, int Deaths, int Assists, string Source);

    /// <summary>One-to-one, closest-first assignment of films to matches within the tolerance.</summary>
    private int Assign(string gamertag, List<TheaterFilmRef> films, IReadOnlyList<MatchCandidate> matches)
    {
        var pairs =
            from f in films
            from m in matches
            where m.GameKey is null || m.GameKey == f.GameKey
            let gap = (f.RecordedAt - m.Start).Duration()
            where gap <= MatchTolerance
            orderby gap
            select (Film: f, Match: m);

        var usedFilms = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var usedMatches = new HashSet<MatchCandidate>(ReferenceEqualityComparer.Instance);
        int count = 0;
        lock (_lock)
        {
            foreach (var (film, match) in pairs)
            {
                if (usedFilms.Contains(film.ClipKey) || usedMatches.Contains(match)) continue;
                usedFilms.Add(film.ClipKey);
                usedMatches.Add(match);
                _store[StoreKey(gamertag, film.ClipKey)] = new StoredFilmStats
                {
                    Gamertag = gamertag,
                    Kills = match.Kills,
                    Deaths = match.Deaths,
                    Assists = match.Assists,
                    Source = match.Source,
                    MatchStart = match.Start,
                };
                count++;
            }
        }
        return count;
    }

    private static bool CalibrateDatePlayedIsStart(List<MatchHistoryData> history, IReadOnlyList<TheaterFilmRef> films)
    {
        int Hits(bool asStart) => films.Count(f => history.Any(m =>
            m.DatePlayed != DateTime.MinValue &&
            (GameKeyFromWaypointTitle(m.HaloTitleId) is not { } g || g == f.GameKey) &&
            (f.RecordedAt - (asStart ? m.DatePlayed : m.DatePlayed.AddSeconds(-m.DurationSeconds))).Duration()
                <= CalibrationTolerance));

        return Hits(asStart: true) >= Hits(asStart: false);
    }

    private static async Task<List<MatchHistoryData>> FetchWaypointHistoryAsync(
        string gamertag, string token, CancellationToken ct)
    {
        var first = await MatchHistory.FetchPageAsync(gamertag, token, 1, ct).ConfigureAwait(false);
        var all = new List<MatchHistoryData>(first.Matches);
        int pages = Math.Clamp(first.MaximumPage, 1, MaxWaypointPages);
        for (int page = 2; page <= pages; page++)
            all.AddRange((await MatchHistory.FetchPageAsync(gamertag, token, page, ct).ConfigureAwait(false)).Matches);
        return all;
    }

    private static string? GameKeyFromWaypointTitle(string titleId) => titleId switch
    {
        "Halo3" => "Halo3",
        "HaloReach" => "HaloReach",
        "Halo2Anniversary" => "Halo2A",
        "Halo4" => "Halo4",
        _ => null,
    };

    /// <summary>
    /// MCC's newest mpcarnagereport*.xml: written at match end; start = write time − seconds played.
    /// </summary>
    private MatchCandidate? ReadLatestCarnageMatch(string gamertag)
    {
        try
        {
            if (!Directory.Exists(CarnageFolder)) return null;
            var file = new DirectoryInfo(CarnageFolder)
                .GetFiles("mpcarnagereport*.xml")
                .OrderByDescending(f => f.LastWriteTime)
                .FirstOrDefault();
            if (file is null) return null;

            XDocument doc;
            using (var stream = new FileStream(file.FullName, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                doc = XDocument.Load(stream);

            var players = doc.Root?.Element("Players")?.Elements("Player").ToList();
            if (players is null || players.Count == 0) return null;

            int Int(XElement el, string name) => int.TryParse(el.Attribute(name)?.Value, out var v) ? v : 0;
            var me = players.FirstOrDefault(p =>
                string.Equals(p.Attribute("mGamertagText")?.Value?.Trim(), gamertag, StringComparison.OrdinalIgnoreCase));
            if (me is null) return null;

            int secondsPlayed = players.Max(p => Int(p, "mSecondsPlayed"));
            if (secondsPlayed <= 0) return null;

            // Only GameEnum 2 (Halo 3) is confirmed; otherwise match on time alone.
            string? gameKey = doc.Root?.Element("GameEnum")?.Attribute("mGameEnum")?.Value == "2" ? "Halo3" : null;

            return new MatchCandidate(
                Start: file.LastWriteTime.AddSeconds(-secondsPlayed),
                GameKey: gameKey,
                Kills: Int(me, "mKills"), Deaths: Int(me, "mDeaths"), Assists: Int(me, "mAssists"),
                Source: "MCC carnage report");
        }
        catch
        {
            return null; // MCC may still be writing it; next refresh retries
        }
    }

    private static string ReadWaypointToken()
    {
        try { return File.Exists(App.StatsTokenPath) ? File.ReadAllText(App.StatsTokenPath).Trim() : ""; }
        catch { return ""; }
    }

    // ── Persistence ───────────────────────────────────────────────────────────

    private static string StoreKey(string gamertag, string clipKey) => $"{gamertag.Trim().ToLowerInvariant()}|{clipKey}";

    private sealed class StoredFilmStats
    {
        public string Gamertag { get; set; } = "";
        public int Kills { get; set; }
        public int Deaths { get; set; }
        public int Assists { get; set; }
        public string Source { get; set; } = "";
        public DateTime MatchStart { get; set; }
        /// <summary>False when the film ends before the game's final scoreboard (quit or cut short).</summary>
        public bool Finalized { get; set; } = true;
        /// <summary>The film was decoded and this gamertag is not in its roster.</summary>
        public bool NotInFilm { get; set; }
    }

    private void Load()
    {
        try
        {
            if (!File.Exists(StorePath)) return;
            var loaded = JsonSerializer.Deserialize<Dictionary<string, StoredFilmStats>>(File.ReadAllText(StorePath));
            if (loaded is not null)
                lock (_lock) _store = new(loaded, StringComparer.OrdinalIgnoreCase);
        }
        catch { /* corrupt store: start fresh, it is rebuilt from the sources */ }
    }

    private void Save()
    {
        try
        {
            string json;
            lock (_lock) json = JsonSerializer.Serialize(_store, new JsonSerializerOptions { WriteIndented = true });
            Directory.CreateDirectory(Path.GetDirectoryName(StorePath)!);
            string tmp = StorePath + ".tmp";
            File.WriteAllText(tmp, json);
            File.Move(tmp, StorePath, overwrite: true);
        }
        catch { }
    }
}
