using System.IO;
using System.Net.Http;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace HaloToolbox;

/// <summary>
/// Prototype: when MCC searches one queue, runs the other ticked ones beside it and keeps whichever matches first.
/// MCC's own first: the Toolbox's searches are cancelled and MCC carries on untouched.
/// Toolbox's first: its seat is held while the player switches MCC to that queue. MCC's new search is then answered with
/// the held match. Handing the match to MCC's existing search instead failed in all 17 live tries, also after the proxy's
/// If-Match bug was fixed: the host dropped the lobby as soon as everyone was in. So MCC really has to change queue, and
/// AutoSwitch does that by pressing its menu keys (PressMenus).
/// Parties: the leader's game reserves every friend's seat in the search it creates and leads them into the match itself
/// (seen in a March 2026 capture), so copying that search covers the party and only the leader needs the Toolbox.
/// StartIdle runs every ticked queue while MCC waits at its menu. A match is then taken by walking MCC to that queue, as in a switch:
/// MCC only takes a match through a search of its own in the match's queue.
/// Has no dependency on the app, so tests/DualQueueChecks can drive it against a fake Xbox.
/// </summary>
internal sealed class DualQueue(DualQueue.SendAsync send, Action<string> log, Func<string, string> learnedFile)
{
    internal delegate Task<(int Code, string Body)> SendAsync(
        HttpMethod method, string url, string contract, string? body, bool ifMatch, CancellationToken token);

    /// <summary>
    /// A queue, from MCC's own findgamehopperdb-v4.xml. Modes lists what it always offers, as "tag games; ...".
    /// Featured modes rotate and are added when MCC is seen searching them.
    /// </summary>
    /// <param name="MatchesInput">MCC keeps controller and mouse players apart here (enforceInputMatching).</param>
    internal sealed record SocialQueue(string Key, string Name, string Hopper, int MaxParty, bool MatchesInput, string Modes, string? Title = null)
    {
        /// <summary>
        /// A fixed playlist without modes to pick. Several share a hopper, so Title (its name inside GameMode) tells them apart.
        /// Giving back a seat here may count as quitting, so these are never ticked by default.
        /// </summary>
        public bool Ranked => Title is not null;
    }

    internal static readonly (string Id, string Name)[] Games =
    [
        ("HaloReach", "Halo Reach"), ("Halo1", "Halo CE"), ("Halo2", "Halo 2"), ("Halo2A", "Halo 2 Anniversary"),
        ("Halo3", "Halo 3"), ("Halo3ODST", "Halo 3 ODST"), ("Halo4", "Halo 4"),
    ];

    private const string Six = "HaloReach Halo1 Halo2 Halo2A Halo3 Halo4";

    internal static readonly SocialQueue[] All =
    [
        new("1v1", "1v1", "Cascade2PTeamMix", 1, true, $"brSlayer {Six}"),
        new("2v2", "2v2", "Cascade4PTeamMix", 2, true,
            $"brSlayer {Six}; flagBomb HaloReach Halo2 Halo3 Halo4; zoneControl HaloReach Halo2 Halo3 Halo4; assetDenial {Six}"),
        new("4v4", "4v4", "Cascade8PTeamMix", 4, true,
            $"brSlayer {Six}; arSlayer {Six}; flagBomb {Six}; zoneControl {Six}; assetDenial {Six}; actionsack {Six}; SWAT {Six}; snipers {Six}"),
        new("8v8", "8v8", "Cascade16PTeamMix", 8, true,
            $"brSlayer {Six}; arSlayer HaloReach Halo4; flagBomb {Six}; zoneControl {Six}; assetDenial HaloReach Halo4; actionsack {Six}; snipers {Six}; heavies HaloReach Halo3 Halo4"),
        new("ffa", "Free for all", "Cascade8PFFAMix", 8, true,
            $"brSlayer {Six}; arSlayer {Six}; zoneControl {Six}; assetDenial {Six}; actionsack {Six}; SWAT HaloReach Halo1 Halo2 Halo3 Halo4; snipers {Six}"),
        new("infection", "Infection", "Cascade12PFFAMix", 12, false, "infection HaloReach Halo2A Halo3 Halo4"),
        new("firefight2", "Firefight (2 players)", "Cascade2PFFAMix", 2, false,
            "firefightSmallScoreAttack12 HaloReach Halo3ODST; firefightSmallBigGuns12 HaloReach Halo3ODST; firefightSmallSnipers12 HaloReach Halo3ODST; firefightSmallFloodfight12 Halo3ODST"),
        new("firefight4", "Firefight (4 players)", "Cascade4PFFAMix", 4, false,
            "firefightHeroic HaloReach Halo3ODST; firefightArcade HaloReach Halo3ODST; firefightBigGuns HaloReach Halo3ODST; firefightSnipers HaloReach Halo3ODST; firefightFloodfight Halo3ODST"),
        new("h3-slayer", "Ranked H3 Team Slayer", "Cascade8PTeamRanked", 4, true, "", "$MP_H3RankedTeamSlayer_Title"),
        new("h3-hardcore", "Ranked H3 Team Hardcore", "Cascade8PTeamRanked", 4, true, "", "$MP_H3TeamHardcore_Title"),
        new("h2a-hardcore", "Ranked H2A Team Hardcore", "Cascade8PTeamRankedLoose", 4, true, "", "$MP_H2ATeamHardcore_Title"),
        new("h2c-hardcore", "Ranked H2C Team Hardcore", "Cascade8PTeamRankedLoose", 4, true, "", "$MP_H2CTeamHardcore_Title"),
        new("reach-hardcore", "Ranked Reach Team Hardcore", "Cascade8PTeamRankedLoose", 4, true, "", "$MP_reachHardcore_Title"),
        new("h3-hardcore-doubles", "Ranked H3 Hardcore Doubles", "Cascade4PTeamRanked", 2, true, "", "$MP_msStore_2v2_Title"),
        new("h3-doubles", "Ranked H3 Team Doubles", "Cascade4PTeamRanked", 2, true, "", "$MP_H3TeamDoubles_Title"),
        new("hce-doubles", "Ranked HCE Hardcore Doubles", "Cascade4PTeamRanked", 2, true, "", "$MP_HCEHardcoreDoubles"),
        new("h4-squad", "Ranked H4 Squad Battle", "Cascade12PTeamRanked", 6, true, "", "$MP_h4SquadBattle_Title"),
        new("invasion", "Ranked Reach Invasion", "Cascade12PTeamMix", 6, true, "", "$MP_reachInvasion_Title"),
    ];

    // GameMode looks like "384673454-$MP_H3RankedTeamSlayer_Title-default-22d8402b58ba53e0-1_3528_0_0".
    private static SocialQueue? Find(string hopper, JsonObject attributes) => All.FirstOrDefault(q => Same(q.Hopper, hopper) &&
        (q.Title is null || Same(((string?)attributes["GameMode"] ?? "").Split('-').ElementAtOrDefault(1), q.Title)));

    /// <summary>
    /// What to pick in MCC's menus. Ranked: Playlist, under Competitive Games. Social: the Game Preset with this queue's size, under
    /// Social Games; Preset is only set when several presets share that size. CUSTOM means the size is then picked by itself.
    /// </summary>
    internal sealed record MenuPath(string Queue, string Preset = "", string Playlist = "")
    {
        public bool Custom => Preset == "CUSTOM";
        /// <summary>The tiles to tick in CUSTOM, asked for once MCC is in Social Games. Null when the preset itself is right.</summary>
        public Func<CancellationToken, Task<MenuTicks?>>? Tiles { get; init; }
        /// <summary>In a party MCC shows messages that it never shows a single player.</summary>
        public bool Party { get; init; }
        /// <summary>False while a friend from the party is missing from MCC's squad.</summary>
        public Func<bool>? PartyHere { get; init; }
        /// <summary>After a game: MCC is not searching, so nothing is cancelled; the walk waits for the menu and stops on PLAY.</summary>
        public bool AfterGame { get; init; }
        /// <summary>Only cancel MCC's search, so it waits at its menu again. Nothing is picked and no search is started.</summary>
        public bool CancelOnly { get; init; }
    }

    internal static MenuPath PathTo(SocialQueue target) => target switch
    {
        { Ranked: true } => new(target.Key, Playlist: PlaylistName(target)),
        { Key: "1v1" } => new(target.Key, "CUSTOM"), // no preset has this size
        // ANY holds every usual 4v4 mode. The others hold a few, and MCC left a match whose mode was not in the preset.
        { Key: "4v4" } => new(target.Key, "ANY"),
        _ => new(target.Key),
    };

    /// <summary>The name MCC's Competitive Games menu shows.</summary>
    internal static string PlaylistName(SocialQueue queue) => queue.Name.Replace("Ranked Reach", "Halo: Reach").Replace("Ranked ", "");

    private static IEnumerable<string> AlwaysOffered(SocialQueue queue) => queue.Ranked ? [] : queue.Modes.Split("; ").Select(row => row.Split(' '))
        .SelectMany(row => row.Skip(1).Select(game => $"{game}_{row[0]}"));

    internal static string GameName(string id) => Games.FirstOrDefault(g => g.Id == id).Name ?? id;

    internal static string ModeName(string tag) => tag switch
    {
        "brSlayer" => "BR Slayer", "arSlayer" => "AR Slayer", "flagBomb" => "Flag and Bomb", "zoneControl" => "Zone Control",
        "assetDenial" => "Asset Denial", "actionsack" => "Action Sack", "snipers" => "Snipers", "heavies" => "Heavies", "infection" => "Infection",
        "firefightSmallScoreAttack12" => "Score Attack", "firefightSmallBigGuns12" or "firefightBigGuns" => "Big Guns",
        "firefightSmallSnipers12" or "firefightSnipers" => "Snipers", "firefightSmallFloodfight12" => "Spore Attack",
        "firefightHeroic" => "Heroic", "firefightArcade" => "Arcade", "firefightFloodfight" => "Flood",
        _ when tag.EndsWith("Featured", StringComparison.Ordinal) => Words(tag[..^8]) + " (featured)",
        _ => Words(tag),
    };

    private static string Words(string id) => id.Length == 0 ? id : string.Concat(id.Select((c, i) =>
        i == 0 ? char.ToUpperInvariant(c).ToString() : char.IsUpper(c) && !char.IsUpper(id[i - 1]) ? $" {char.ToLowerInvariant(c)}" : c.ToString()));

    private const string TicketTemplate = "CascadeMatchTicketSession";
    private const string MatchTemplate = "CascadeMatchmaking";

    // Xbox's published limits, counted per player and game, so shared with MCC ("Fine-grained rate limiting", read 2026-12-21):
    // searches 10 per 15 seconds and 100 per 5 minutes, sessions 30 per 15 seconds and 300 per 5 minutes. At the limit Xbox answers
    // 429, and a request it turned away still counts.
    private const int SearchBurst = 10, SearchSustain = 100;
    // MCC's own cancel and new search must never be the ones Xbox turns away, so that much is always left free for it.
    private const int MccSearchRoom = 2, MccSearchRoomLong = 10, MccCancelRoomLong = 4;
    // Reading the searches gives way to everything else that uses sessions: the starts, the hand-over, and MCC itself.
    private const int FastPollBudget = 180, PollBurst = 20, PollSustain = 250;

    // Shortened by the tests.
    internal TimeSpan PollInterval { get; init; } = TimeSpan.FromMilliseconds(750);
    internal TimeSpan SlowPollInterval { get; init; } = TimeSpan.FromSeconds(1.5); // once the fast budget is used up
    internal TimeSpan SearchWindow { get; init; } = TimeSpan.FromSeconds(15);
    private TimeSpan SustainWindow => SearchWindow * 20; // Xbox's long window is always 20 of its short ones
    internal TimeSpan RetryInterval { get; init; } = TimeSpan.FromMilliseconds(500);
    internal TimeSpan SwitchWait { get; init; } = TimeSpan.FromSeconds(12); // the other players give up after about 19 s
    internal TimeSpan PartyExtra { get; init; } = TimeSpan.FromSeconds(2); // a party has more messages to get past; MCC needs about 3 s to join after the switch
    internal TimeSpan MenuWait { get; init; } = TimeSpan.FromSeconds(2.5); // for MCC's new search, after PLAY was pressed
    private static readonly TimeSpan LateLook = TimeSpan.FromMilliseconds(100); // how often a held match looks whether Auto-switch was ticked
    internal TimeSpan DescribeWait { get; init; } = TimeSpan.FromSeconds(1);
    internal TimeSpan TapWait { get; init; } = TimeSpan.FromSeconds(2.5);
    internal TimeSpan JoinWait { get; init; } = TimeSpan.FromSeconds(12);
    internal TimeSpan ConnectWindow { get; init; } = TimeSpan.FromSeconds(45); // MCC gives up on a host after about 19 s

    private readonly object _lock = new();
    private bool _enabled;
    private bool _closing;
    private HashSet<string> _selected = ["4v4", "8v8"];
    private IReadOnlyDictionary<string, string[]> _modes = new Dictionary<string, string[]>(); // chosen modes by queue key
    private readonly Queue<long> _sessionCalls = new(), _searchCalls = new();
    private Pair? _shown; // newest pair, kept after it ends so the panel can show the outcome
    private string _scid = "", _xuid = "";
    private readonly HashSet<string> _timed = new(StringComparer.OrdinalIgnoreCase), _squadRead = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _left = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _failed = new(StringComparer.OrdinalIgnoreCase); // matches MCC could not connect to; Xbox can offer them again
    private JsonObject? _lastCreate; // MCC's newest ticket-session document
    private string _lastCreateName = "";
    // The party's ID, from its squad session. MCC sends this same number as the search's PartyID (10 of 10 matches in the October captures).
    private string _partyId = "", _partyIdOf = "";
    private string _clientVersion = ""; // MCC's version as its squad names it, e.g. "1_3528_0_0": the same as the end of a search's GameMode
    private Pair? _pair;
    private Task _pairTask = Task.CompletedTask;
    private readonly Dictionary<string, MatchJoin> _joins = new(StringComparer.OrdinalIgnoreCase); // by match name

    /// <summary>A match MCC took a seat in. Its own (not swapped) joins are only logged, for comparison.</summary>
    /// <param name="Origin">For a swap: where MCC was searching before it was moved.</param>
    /// <param name="Idle">The Toolbox searched while MCC waited at its menu.</param>
    private sealed record MatchJoin(long At, string Kind, bool Swapped, Origin? Origin = null, bool Idle = false);

    /// <summary>The queue and modes MCC searched before a switch, and who searched.</summary>
    private sealed record Origin(SocialQueue Queue, string[] Modes, string[] Party);

    /// <summary>
    /// MCC could not connect to a match it was moved into. Within about a second it searches the queue it was moved to by itself; that
    /// search is cancelled and MCC is walked back to where the player was searching.
    /// </summary>
    private sealed class Return(Origin origin, long until)
    {
        public Origin Origin { get; } = origin;
        public long Until { get; } = until; // MCC's own new search must start before this
        public bool Walking;                // the keys are being pressed
        /// <summary>
        /// The game was played to the end. MCC does not search again by itself then, so the walk starts from its menu as soon as that
        /// shows, and stops on PLAY: QUEUE searches again from there, or the player does.
        /// </summary>
        public bool AfterGame { get; init; }
        /// <summary>
        /// MCC was waiting at its menu while the Toolbox searched. Its own new search is only cancelled, so it waits there again and the
        /// Toolbox searches every queue again.
        /// </summary>
        public bool ToMenu { get; init; }
        public string Session = "", Ticket = "";
        public CancellationTokenSource Stop { get; } = new();
        public TaskCompletionSource Stopped { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously); // MCC's search ended
        public TaskCompletionSource Arrived { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously); // the new search started
    }

    private Return? _return;
    internal TimeSpan ReturnWait { get; init; } = TimeSpan.FromSeconds(15); // for MCC's own search after it gave up on a match
    internal TimeSpan ReturnFor { get; init; } = TimeSpan.FromSeconds(30);  // for the whole walk back
    internal TimeSpan AfterGameFor { get; init; } = TimeSpan.FromSeconds(90); // the scoreboard after a game, then the walk back
    /// <summary>
    /// A lobby can break up later than ConnectWindow without a game ever starting (2026-12-20: after 76 s, at 5 packets/s). MCC then
    /// searches again by itself about 1 s later, which it never does after a game. A search this soon after leaving is taken as that.
    /// </summary>
    internal TimeSpan OwnSearchWait { get; init; } = TimeSpan.FromSeconds(4);


    // The match MCC is in, from joining it until it leaves or searches again. The overlay stays away while a game is played.
    private string? _inMatch;
    private long _inMatchSince;
    internal TimeSpan LobbyTime { get; init; } = TimeSpan.FromSeconds(10);

    /// <summary>MCC has been in a match for longer than its first seconds of joining, so a game is being played.</summary>
    public bool Playing { get { lock (_lock) return _inMatch is not null && Environment.TickCount64 - _inMatchSince > LobbyTime.TotalMilliseconds; } }

    /// <summary>The queue MCC is being taken back to after a game, while that is going on.</summary>
    public string? ReturningTo { get { lock (_lock) return _return is { AfterGame: true } back ? back.Origin.Queue.Name : null; } }

    private readonly Dictionary<string, Roster> _rosters = new(StringComparer.OrdinalIgnoreCase); // last one MCC read, per match

    private sealed record Roster(int Members, int Active, bool HostPresent);

    public event Action<string>? StatusChanged;
    /// <summary>A match is being held: the player must search this queue in MCC now.</summary>
    public event Action<string>? SwitchRequested;
    /// <summary>
    /// Press MCC's menu keys (PressMenus) instead of asking the player to switch. The player is still asked when that cannot
    /// work or fails.
    /// </summary>
    public bool AutoSwitch { get; set; }
    /// <summary>
    /// Cancels MCC's search, moves to the preset and starts the new search. The task it gets ends when MCC has stopped searching.
    /// Returns null when done, or why it stopped.
    /// </summary>
    public Func<MenuPath, Task, CancellationToken, Task<string?>>? PressMenus { get; set; }
    /// <summary>
    /// Which of MCC's screens shows, without pressing anything. After a game MCC sits on FIND GAME with the players it just played with,
    /// counting down to its own next search: that is not its menu, and a match found then cannot be taken (seen 2026-12-21, seat lost).
    /// </summary>
    public Func<Task<MenuPage>>? LookAtMenu { get; set; }
    /// <summary>
    /// When MCC last wrote its report of a finished game (UTC), or null. MCC writes it the moment a game ends, about half a minute
    /// before its scoreboard closes (38 s on 2026-12-21), so a report newer than the join says a game was really played. A search MCC
    /// starts by itself soon after such a game is cancelled; without a game it is left to the usual rules.
    /// </summary>
    public Func<DateTime?>? GameReport { get; set; }
    public string Status { get; private set; } = "Off.";
    public bool Enabled { get { lock (_lock) return _enabled; } }
    public IReadOnlySet<string> Selected { get { lock (_lock) return _selected; } }

    /// <summary>One search as Xbox last reported it. ConfirmedAt is null until Xbox has answered.</summary>
    internal sealed record QueueRow(string Name, string Modes, string Ticket, string State, DateTimeOffset? ConfirmedAt = null);

    // While MCC waits at its menu it has no search of its own to show.
    public IReadOnlyList<QueueRow> Queues { get { lock (_lock) return _shown is { } pair ? [.. pair.Idle && pair.Mcc.Ticket.Length == 0 ? [] : new[] { pair.Mcc }, .. pair.Extras.Select(e => e.Row)] : []; } }

    // â”€â”€ History: the matches found while Multi Queue was running â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

    /// <summary>
    /// One match that was found. Modes is what it can turn out to be ("Halo 3: Team Heavies"), empty for a ranked playlist, whose name
    /// says it. Server is empty until MCC is given its game server.
    /// </summary>
    internal sealed record HistoryRow(DateTimeOffset At, string Queue, string Modes, string Server, string Result);

    private sealed class FoundMatch(string match, string queue, string modes)
    {
        public string Match { get; } = match;
        public string Queue { get; } = queue;
        public DateTimeOffset At { get; } = DateTimeOffset.Now;
        public string Modes = modes, Server = "", Result = FoundResult;
    }

    private const string FoundResult = "Found", JoinedResult = "Joined";
    private const int HistoryKept = 50;
    private static readonly TimeSpan ServerWithin = TimeSpan.FromMinutes(3); // a server seen later belongs to something else
    private readonly List<FoundMatch> _history = []; // newest first

    /// <summary>Goes up with every change to History, so the tab only redraws it then.</summary>
    public int HistoryVersion { get; private set; }

    /// <summary>The matches found since the Toolbox started, newest first. Not saved.</summary>
    public IReadOnlyList<HistoryRow> History
    {
        get { lock (_lock) return [.. _history.Select(f => new HistoryRow(f.At, f.Queue, f.Modes, f.Server, f.Result))]; }
    }

    private void NoteFound(string? match, string queue, string modes)
    {
        if (match is not { Length: > 0 }) return;
        lock (_lock)
        {
            _history.RemoveAll(f => Same(f.Match, match)); // MCC may have tried this same match before
            _history.Insert(0, new FoundMatch(match, queue, modes));
            if (_history.Count > HistoryKept) _history.RemoveAt(_history.Count - 1);
            HistoryVersion++;
        }
    }

    /// <param name="only">Change the result only while it is still this.</param>
    private void NoteMatch(string? match, string? modes = null, string? result = null, string? only = null)
    {
        lock (_lock)
        {
            if (match is null || _history.FirstOrDefault(f => Same(f.Match, match)) is not { } found) return;
            if (modes is { Length: > 0 }) found.Modes = modes;
            if (result is not null && (only is null || found.Result == only)) found.Result = result;
            HistoryVersion++;
        }
    }

    /// <summary>MCC was given its game server: it belongs to the match MCC is in, or else the one found last.</summary>
    public void ObserveServer(string server)
    {
        if (server.Length == 0) return;
        lock (_lock)
        {
            var found = _history.FirstOrDefault(f => Same(f.Match, _inMatch)) ?? _history.FirstOrDefault();
            if (found is null || found.Result is not (FoundResult or JoinedResult) || DateTimeOffset.Now - found.At > ServerWithin) return;
            found.Server = server;
            HistoryVersion++;
        }
    }

    /// <summary>MCC's search and every search the Toolbox runs beside it.</summary>
    private sealed class Pair(string scid, string mccSession, string mccTicket, SocialQueue queue)
    {
        public string Scid { get; } = scid;
        public SocialQueue MccQueue { get; set; } = queue;
        public string MccSession { get; set; } = mccSession;
        public string MccTicket { get; set; } = mccTicket;
        public string PartyId { get; init; } = "";
        /// <summary>MCC waits at its menu: MccSession and MccTicket stay empty until it is walked to the queue that matched.</summary>
        public bool Idle { get; init; }
        public required string[] Party { get; init; } // everyone's Xbox ID, sorted
        public required Origin Origin { get; init; }   // MCC's own search when this began; MccQueue changes on a switch
        public required QueueRow Mcc;
        public required IReadOnlyList<Extra> Extras { get; init; }
        public Extra? Winner;       // the Toolbox's search that matched first, holding a seat for us
        public long HeldSince;
        public string[]? Accepted;  // the modes every other player in the winner's match accepted; empty means all, null not read yet
        public TaskCompletionSource Described { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously); // Accepted is known
        public string[]? MccModes;  // what MCC really searched after the switch
        public bool Held;           // waiting for MCC to be switched to the winner's queue
        public bool Pressing;       // the Toolbox is doing that, not the player
        public bool HandingOff;     // MCC's next read gets the winner's match
        public CancellationTokenSource Stop { get; } = new();
        public TaskCompletionSource MccStopped { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously); // while Held
        public TaskCompletionSource Switched { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public TaskCompletionSource Delivered { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public TaskCompletionSource Joined { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
    }

    /// <summary>One search the Toolbox runs itself.</summary>
    private sealed class Extra(SocialQueue queue, JsonObject attributes)
    {
        public SocialQueue Queue { get; } = queue;
        public JsonObject Attributes { get; } = attributes;
        public string Session { get; } = Guid.NewGuid().ToString();
        public required QueueRow Row;
        public bool Opened;       // may exist on Xbox
        public bool Live;         // Xbox accepted it and it has not ended
        public string? Target;    // the match it found
        public JsonObject? Found; // Xbox's own "found" document
    }

    /// <summary>
    /// Which queues to run beside MCC's own, and which modes ("Halo3_brSlayer") to search in each. A queue without a
    /// choice uses the modes MCC last searched there. Applies from MCC's next search.
    /// </summary>
    public void Select(IEnumerable<string> keys, IReadOnlyDictionary<string, string[]>? modes = null)
    {
        bool idle;
        lock (_lock)
        {
            _selected = [.. keys];
            if (modes is not null) _modes = modes;
            idle = _enabled && _pair is null;
        }
        if (idle) Report(ReadyText());
    }

    /// <summary>
    /// What MCC's own schedule says a queue (by its Xbox queue name) offers this week, see PlaylistSchedule. Null from it means
    /// the schedule could not be read.
    /// </summary>
    public Func<string, IReadOnlyCollection<string>?>? OfferedNow { get; set; }

    /// <summary>
    /// Every mode this queue offers now: the fixed ones, then this week's featured ones from MCC's schedule. Without the schedule
    /// the featured ones are those MCC searched in the last two weeks, which can name a mode that has rotated out.
    /// </summary>
    public IReadOnlyList<string> Options(SocialQueue queue)
    {
        var featured = !queue.Ranked && OfferedNow?.Invoke(queue.Hopper) is { } scheduled ? scheduled
            : Featured(queue).Where(f => DateTime.UtcNow - f.Value < FeaturedFor).Select(f => f.Key);
        return [.. AlwaysOffered(queue).Union(featured.Order())];
    }

    private static readonly TimeSpan FeaturedFor = TimeSpan.FromDays(14);
    private const string FeaturedKey = "featured";

    // Mode -> when MCC last searched it. The newest learned search counts too.
    private Dictionary<string, DateTime> Featured(SocialQueue queue)
    {
        var seen = new Dictionary<string, DateTime>();
        if (queue.Ranked) return seen;
        if (ReadLearned(FeaturedKey)?[queue.Key] is JsonObject saved)
            foreach (var (mode, at) in saved)
                if (DateTime.TryParse((string?)at, null, System.Globalization.DateTimeStyles.AdjustToUniversal, out var when)) seen[mode] = when;
        if (ReadLearned(queue.Key) is { } learned)
        {
            var at = File.GetLastWriteTimeUtc(learnedFile(queue.Key));
            foreach (string mode in ModesOf(learned).Except(AlwaysOffered(queue)))
                if (!seen.TryGetValue(mode, out var before) || before < at) seen[mode] = at;
        }
        return seen;
    }

    // Called before a newer search replaces the learned one, which may not include every featured mode.
    private void RememberFeatured(SocialQueue queue, JsonObject attributes)
    {
        var seen = Featured(queue);
        foreach (string mode in ModesOf(attributes).Except(AlwaysOffered(queue))) seen[mode] = DateTime.UtcNow;
        if (seen.Count == 0) return;
        var all = ReadLearned(FeaturedKey) ?? [];
        all[queue.Key] = new JsonObject(seen.Where(f => DateTime.UtcNow - f.Value < FeaturedFor)
            .Select(f => KeyValuePair.Create(f.Key, (JsonNode?)f.Value.ToString("o"))));
        File.WriteAllText(learnedFile(FeaturedKey), all.ToJsonString());
    }

    internal static IEnumerable<string> ModesOf(JsonObject attributes) =>
        attributes["AllowedGameModes"] is JsonArray modes ? modes.Select(m => (string?)m ?? "").Where(m => m.Length > 0) : [];

    // Null when the player ticked no mode that is on offer.
    private JsonArray? ChosenModes(SocialQueue queue, JsonObject learned)
    {
        IReadOnlyDictionary<string, string[]> choices;
        lock (_lock) choices = _modes;
        string[] modes = !queue.Ranked && choices.TryGetValue(queue.Key, out var chosen) ? [.. chosen.Intersect(Options(queue))] : [.. ModesOf(learned)];
        // Xbox gets the list in the order MCC sends it.
        return modes.Length == 0 ? null : new JsonArray([.. modes.Order(StringComparer.Ordinal).Select(m => (JsonNode)m)]);
    }

    public void SetEnabled(bool enabled)
    {
        lock (_lock)
        {
            if (_enabled == enabled) return;
            _enabled = enabled;
            _moving = null;
            CancelReturn();
        }
        End(enabled ? "turned on again" : "turned off");
        Report(enabled ? ReadyText() : "Off.");
    }

    /// <summary>Ends any running searches and gives their cleanup a short chance to finish.</summary>
    public void Shutdown(TimeSpan wait)
    {
        lock (_lock)
        {
            _closing = true; // cancel everything now instead of pacing it
            _gameWatch?.Cancel();
        }
        IdleAuto = false;
        SetEnabled(false);
        Task task;
        lock (_lock) task = _pairTask;
        try { task.Wait(wait); } catch (AggregateException) { }
        lock (_lock) _closing = false;
    }

    // ── Observations from the proxy ──────────────────────────────────────────

    /// <summary>MCC wrote a session document (PUT).</summary>
    public void ObserveSessionPut(Uri uri, string body)
    {
        if (!TryParseSession(uri, out string template, out string name) || TryParse(body) is not { } root) return;
        if (Same(template, SquadTemplate)) NotePartyId(name, root, uri); // MCC writes it on its own, without a member
        if (root["members"] is not JsonObject members || !members.ContainsKey("me")) return;
        var me = members["me"];
        // A search's member needs MCC's live notification connection, and it changes when MCC reconnects.
        if ((string?)me?["properties"]?["system"]?["connection"] is { Length: > 0 } connection)
            lock (_lock) _connection = connection;
        if (Same(template, SquadTemplate)) ObserveSquadPut(name, me);

        if (Same(template, TicketTemplate))
        {
            if (me is null) EndFor(name);
            else if (root["constants"] is not null)
            {
                lock (_lock)
                {
                    _lastCreate = root;
                    _lastCreateName = name;
                    _scid = uri.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries)[1];
                    _xuid = (string?)me["constants"]?["system"]?["xuid"] ?? "";
                }
                SaveSearchBase(root);
            }
        }
        else if (Same(template, MatchTemplate) && me is null) ObserveMatchLeave(name);
        else if (Same(template, MatchTemplate) && me?["properties"]?["system"]?["active"] is JsonValue active &&
                 active.TryGetValue<bool>(out bool isActive) && isActive)
        {
            bool normal = false, stopReturn = false;
            lock (_lock)
            {
                if (!Same(_inMatch, name)) (_inMatch, _inMatchSince) = (name, Environment.TickCount64);
                _mccSearch = null; // MCC is done searching once it is in a match
                if (_pair is { HandingOff: true, Winner: { } winner } pair && Same(winner.Target, name))
                {
                    // MCC may have tried this same match by itself before, so start its record again.
                    // From the menu the origin only says who was searching: there MCC goes back to its menu, not to a queue.
                    _joins[name] = new MatchJoin(Environment.TickCount64, winner.Queue.Name, true, pair.Origin, pair.Idle);
                    _left.Remove(name);
                    _rosters.Remove(name);
                    _timed.Remove(name);
                    _squadRead.Remove(name);
                    pair.Joined.TrySetResult();
                    NoteMatch(name, result: JoinedResult);
                }
                else
                {
                    normal = _joins.TryAdd(name, new MatchJoin(Environment.TickCount64, "Normal", false));
                    if (normal) NoteMatch(name, result: JoinedResult);
                    stopReturn = normal && _return is not null;
                    if (stopReturn) CancelReturn(); // no key may be pressed while MCC joins a match
                }
                if (!Same(_gameWatchFor, name)) WatchForGameEnd(name);
            }
            if (normal) log($"MCC joined a match by itself ({name}){(stopReturn ? ", so it is not taken back" : "")}.");
        }
    }

    /// <summary>
    /// True for a match MCC was swapped into. Rejoin protection must not block MCC from leaving one:
    /// that would strand the player in a match MCC has given up on, holding a real player's seat.
    /// </summary>
    public bool WasHandedOver(Uri uri)
    {
        lock (_lock) return TryParseSession(uri, out _, out string name) && _joins.GetValueOrDefault(name) is { Swapped: true };
    }

    /// <summary>Called with every match document Xbox sends MCC. Shows whether a failed match had already lost its host.</summary>
    public void ObserveMatchDocument(Uri uri, string body)
    {
        if (!TryParseSession(uri, out string template, out string name) || !Same(template, MatchTemplate) ||
            TryParse(body) is not { } root || root["members"] is not JsonObject members) return;
        string host = (string?)root["properties"]?["custom"]?["host_xuid"] ?? "";
        string self;
        lock (_lock) self = _xuid.Length > 0 ? _xuid : _squadMe;
        if (self.Length > 0 && members.FirstOrDefault(m => (string?)m.Value?["constants"]?["system"]?["xuid"] == self).Value?["properties"]?["system"]?["serverMeasurements"]
            is JsonObject pings) RefreshLatencies(pings);
        var roster = new Roster(members.Count,
            members.Count(m => m.Value?["properties"]?["system"]?["active"]?.ToString() == "true"),
            host.Length == 0 || members.Any(m => (string?)m.Value?["constants"]?["system"]?["xuid"] == host));
        double seconds;
        string late = "";
        MatchJoin? join;
        lock (_lock)
        {
            if (!_joins.TryGetValue(name, out join) || _rosters.GetValueOrDefault(name) == roster) return;
            _rosters[name] = roster;
            seconds = (Environment.TickCount64 - join.At) / 1000.0;
            // Both times come from Xbox, so the PC clock does not matter.
            var mine = members.FirstOrDefault(m => (string?)m.Value?["constants"]?["system"]?["xuid"] == _xuid).Value;
            if (DateTimeOffset.TryParse(root["startTime"]?.ToString(), out var made) &&
                DateTimeOffset.TryParse(mine?["joinTime"]?.ToString(), out var joined) && _timed.Add(name))
                late = $" MCC joined {(joined - made).TotalSeconds:0.0} s after the match was made.";
        }
        log($"{join.Kind} match at {seconds:0.0} s: {roster.Members} players, {roster.Active} active, host {(roster.HostPresent ? "present" : "GONE")}.{late}");
    }

    /// <summary>
    /// MCC read its own squad session. In the October captures all 9 joins that held did this 3 to 5 s in,
    /// and the failed ones did not, so it is the earliest visible sign that MCC got through to the lobby.
    /// </summary>
    public void ObserveSquadRead()
    {
        if (Connecting is not { Seconds: > 2 and < 15 } join) return;
        lock (_lock)
            if (!_squadRead.Add(join.Name)) return;
        log($"{join.Kind} match at {join.Seconds:0.0} s: MCC re-read its squad, as it does in joins that work.");
    }

    // ── The party ────────────────────────────────────────────────────────────

    private const string SquadTemplate = "CascadeSquadSession";
    private string _squad = "", _squadMe = "", _leader = ""; // leader: the squad's host when that is somebody else
    private string[]? _squadMembers; // null until seen

    /// <summary>Somebody else leads the party. Then only their MCC searches, so this Toolbox has nothing to add to or switch.</summary>
    public bool NotLeader { get { lock (_lock) return _leader.Length > 0; } }

    // MCC entered or left a squad. A friend's squad is only known to have others in it once it is read.
    private void ObserveSquadPut(string name, JsonNode? me)
    {
        lock (_lock)
        {
            if (me is null && !Same(name, _squad)) return;
            if ((string?)me?["constants"]?["system"]?["xuid"] is { Length: > 0 } xuid) _squadMe = xuid;
            if (me is not null && Same(name, _squad)) return;
            _squad = me is null ? "" : name;
            _squadMembers = me is null || _squadMe.Length == 0 ? null : [_squadMe];
        }
        SetLeader("");
    }

    /// <summary>Called with every squad document Xbox sends MCC.</summary>
    public void ObserveSquad(Uri uri, string body)
    {
        if (!TryParseSession(uri, out string template, out string name) || !Same(template, SquadTemplate) ||
            TryParse(body) is not { } root || root["members"] is not JsonObject members) return;
        string[] all = [.. members.Select(m => (string?)m.Value?["constants"]?["system"]?["xuid"] ?? "").Where(x => x.Length > 0)];
        string host = (string?)root["properties"]?["custom"]?["host_xuid"] ?? "", leader;
        lock (_lock)
        {
            string me = _squadMe.Length > 0 ? _squadMe : _xuid;
            if (me.Length == 0 || !all.Contains(me)) return; // not this player's squad
            (_squad, _squadMembers) = (name, all);
            if ((string?)root["properties"]?["custom"]?["halo_squad_session_id"] is { Length: > 0 } id) (_partyId, _partyIdOf) = (id, name);
            if ((string?)root["properties"]?["custom"]?["client_version"] is { Length: > 0 } version) _clientVersion = version;
            if (_connection.Length == 0 && members.FirstOrDefault(m => (string?)m.Value?["constants"]?["system"]?["xuid"] == me).Value?["properties"]?["system"]?["connection"]
                is JsonValue connection && (string?)connection is { Length: > 0 } live) _connection = live;
            leader = host != me && all.Contains(host) ? host : "";
        }
        SetLeader(leader);
    }

    private void SetLeader(string leader)
    {
        bool idle;
        lock (_lock)
        {
            if (_leader == leader) return;
            bool same = _leader.Length > 0 == leader.Length > 0;
            _leader = leader;
            if (same) return;
            idle = _enabled && _pair is null;
        }
        log(leader.Length > 0 ? "Somebody else leads the party." : "This player leads the party, or is alone.");
        if (idle) Report(ReadyText());
    }

    private void ObserveMatchLeave(string name)
    {
        bool brokeUp, played;
        double seconds;
        MatchJoin? join, own = null;
        lock (_lock)
        {
            if (Same(_inMatch, name)) _inMatch = null;
            if (!_joins.TryGetValue(name, out join) || !_left.Add(name)) return;
            seconds = (Environment.TickCount64 - join.At) / 1000.0;
            played = _gameOver.Contains(name);
            _autoSearchUntil = played ? Environment.TickCount64 + (long)AutoSearchWait.TotalMilliseconds : 0;
            // A game MCC found itself: with QUEUE on, its next search by itself is cancelled as well.
            if (played && !join.Swapped && _idleLoop is not null)
                own = join with { Origin = new Origin(All[0], [], _squadMembers is { Length: > 0 } squad ? [.. squad.Order()] : [_xuid]) };
            brokeUp = _rosters.GetValueOrDefault(name) is { HostPresent: false };
        }
        StopMoving();
        log($"MCC left the {join.Kind} match after {seconds:0.0} s.");
        NoteMatch(name, result: seconds > ConnectWindow.TotalSeconds ? $"In the match for {(int)seconds / 60}:{(int)seconds % 60:00}"
            : brokeUp ? "The host left before the game" : "Could not connect");
        if (own is not null) WaitAtMenu(own, AutoSearchWait);
        if (!join.Swapped) return;
        if (seconds > ConnectWindow.TotalSeconds)
        {
            if (join.Idle)
            {
                // After a game MCC searches the same queue again by itself a few seconds later (5 s on 2026-12-22).
                // Without a game this is for a lobby that broke up late.
                WaitAtMenu(join, played ? AutoSearchWait : OwnSearchWait);
                SearchAgainAfterIdleGame();
            }
            else ReturnAfterGame(join);
            return;
        }
        // MCC searches again by itself within a second, in the queue it was moved to. With automatic switching it is walked back
        // to where the player was searching, or to its menu if it was waiting there; otherwise the Toolbox's searches start with
        // that search.
        string what = brokeUp ? $"The {join.Kind} host left and the match broke up" : $"MCC could not connect to the {join.Kind} match";
        bool goBack;
        lock (_lock)
        {
            _failed.Add(name);
            goBack = _enabled && AutoSwitch && PressMenus is not null && !join.Idle && join.Origin is { } origin && origin.Queue.Name != join.Kind;
            CancelReturn();
            if (goBack) _return = new Return(join.Origin!, Environment.TickCount64 + (long)ReturnWait.TotalMilliseconds);
        }
        bool toMenu = join.Idle && WaitAtMenu(join, ReturnWait);
        Report(goBack ? $"{what}. Taking MCC back to {join.Origin!.Queue.Name} once it searches again. Do not touch the controls."
            : toMenu ? $"{what}. Taking MCC back to its menu once it searches again. Do not touch the controls."
            : $"{what}. Multi Queue stays on and continues with MCC's next search.");
    }

    /// <summary>
    /// MCC was waiting at its menu when it was moved into this match. If it now searches again by itself within <paramref name="wait"/>,
    /// that search is cancelled, so MCC waits at its menu again instead of sitting in one queue. False when the keys may not be pressed.
    /// </summary>
    private bool WaitAtMenu(MatchJoin join, TimeSpan wait)
    {
        lock (_lock)
        {
            CancelReturn();
            if (!_enabled || !AutoSwitch || PressMenus is null || join.Origin is not { } origin) return false;
            _return = new Return(origin, Environment.TickCount64 + (long)wait.TotalMilliseconds) { ToMenu = true };
            return true;
        }
    }

    /// <summary>
    /// A game MCC was moved into has ended, and the player was searching another queue before it. MCC's menu is walked back to that
    /// queue once it shows, without starting a search. If MCC searches the game's queue again by itself first (5 s after it left the
    /// match on 2026-12-22), <see cref="TryReturn"/> cancels that and searches the player's queue instead.
    /// </summary>
    private void ReturnAfterGame(MatchJoin join)
    {
        Return? back = null;
        string? skip;
        lock (_lock)
        {
            CancelReturn();
            skip = ReturnSkip(join);
            if (skip is { Length: 0 }) return;
            if (skip is null)
            {
                back = new Return(join.Origin!, Environment.TickCount64) { AfterGame = true, Walking = true };
                _return = back;
            }
        }
        if (back is null)
        {
            log($"Not taking MCC back to {join.Origin!.Queue.Name} after the game: {skip}.");
            return;
        }
        Report($"Game over. Taking MCC back to {back.Origin.Queue.Name} once its menu shows. Do not touch the controls.");
        _ = Task.Run(() => ReturnAfterGameAsync(back, join.Kind));
    }

    // Inside the lock. Null when MCC is walked back to the player's queue after this game; otherwise why not, empty when there is
    // nothing to go back to.
    private string? ReturnSkip(MatchJoin join) =>
        !_enabled || !AutoSwitch || PressMenus is null || join.Origin is not { } origin || origin.Queue.Name == join.Kind ? ""
        : _squadMembers is { } squad && !squad.Order().SequenceEqual(origin.Party) ? "the party changed"
        : _leader.Length > 0 ? "somebody else leads the party" : null;

    // ── When a game ends ─────────────────────────────────────────────────────
    //
    // When a game's scoreboard closes, MCC searches the same queue again by itself (5 s after it left the match on 2026-12-22). With
    // Auto-switch on that search is cancelled with MCC's own Back key as soon as it starts (0.2 s on 2026-12-22 16:08), so the next
    // search is Multi Queue's. Back on MCC's screen before that search was tried and removed: MCC takes about a minute to leave then.

    private CancellationTokenSource? _gameWatch;
    private string _gameWatchFor = "";
    internal TimeSpan ReportLook { get; init; } = TimeSpan.FromSeconds(2); // for MCC's report of the game
    /// <summary>
    /// After a game that was played, a search MCC starts this soon after leaving the match is its own (it came 5 s after on 2026-12-22),
    /// not the player's. With QUEUE on it is cancelled, so MCC waits at its menu and every queue is searched again.
    /// </summary>
    internal TimeSpan AutoSearchWait { get; init; } = TimeSpan.FromSeconds(15);
    private readonly HashSet<string> _gameOver = new(StringComparer.OrdinalIgnoreCase); // matches whose game was played to its report
    private long _autoSearchUntil;
    private readonly HashSet<string> _unwanted = new(StringComparer.OrdinalIgnoreCase); // searches of MCC's own whose match is kept from it

    // Inside the lock. MCC took a seat in this match.
    private void WatchForGameEnd(string name)
    {
        _gameWatch?.Cancel();
        var watch = _gameWatch = new CancellationTokenSource();
        _gameWatchFor = name;
        var joined = DateTime.UtcNow;
        _ = Task.Run(() => WatchForGameEndAsync(name, joined, watch.Token));
    }

    /// <summary>
    /// Notes that this match's game was played to its end, which is when MCC writes its report of the game. A match MCC leaves without
    /// one never started: the lobby broke up, or MCC could not connect. Never throws.
    /// </summary>
    private async Task WatchForGameEndAsync(string name, DateTime joined, CancellationToken token)
    {
        try
        {
            if (GameReport is not { } report) return;
            while (!(report() > joined))
            {
                lock (_lock)
                    if (_left.Contains(name)) return;
                await Task.Delay(ReportLook, token);
            }
            lock (_lock) _gameOver.Add(name);
            log("MCC wrote its report of the game, so the game is over.");
        }
        catch (OperationCanceledException) { }
        catch (Exception ex) { log($"Watching for the end of the game stopped after an error: {ex.GetBaseException().Message}"); }
    }

    /// <summary>Walks MCC's menu back to the player's queue and stops on PLAY. Never throws.</summary>
    private async Task ReturnAfterGameAsync(Return back, string from)
    {
        var origin = back.Origin;
        var path = ReturnPath(origin, out string modes) with { AfterGame = true };
        if (origin.Party.Length > 1)
            path = path with { Party = true, PartyHere = () => { lock (_lock) return _squadMembers is null || origin.Party.All(_squadMembers.Contains); } };
        log($"Menu switch back after the game, from {from} to {origin.Queue.Name}{modes}.");
        string? problem;
        using var stop = CancellationTokenSource.CreateLinkedTokenSource(back.Stop.Token);
        stop.CancelAfter(AfterGameFor);
        try
        {
            problem = await PressMenus!(path, Task.CompletedTask, stop.Token);
        }
        catch (OperationCanceledException) when (back.Stop.IsCancellationRequested) { return; } // turned off, a search or a match
        catch (OperationCanceledException) { problem = "MCC's menu did not show in time"; }
        catch (Exception ex) { problem = ex.GetBaseException().Message; }
        lock (_lock)
        {
            if (!ReferenceEquals(_return, back)) return;
            _return = null;
        }
        if (problem is null)
        {
            Report(IdleAuto ? $"MCC is back on {origin.Queue.Name}. Searching again without MCC in a moment."
                : $"MCC is back on {origin.Queue.Name}. Press PLAY to search{(Selected.Count > 0 ? " it and the ticked queues" : "")} again.");
            return;
        }
        log($"The menu switch back after the game stopped: {problem}.");
        Report($"Could not take MCC back to {origin.Queue.Name}: {problem}. Pick it in MCC yourself.");
    }

    // Called inside the lock.
    private void CancelReturn()
    {
        _return?.Stop.Cancel();
        _return = null;
    }

    /// <summary>
    /// MCC started a search. True when it is the search MCC started by itself after a failed connection, which is now being replaced
    /// by one in the queue the player was searching, so the Toolbox must not start its searches beside it.
    /// </summary>
    private bool TryReturn(SocialQueue searched, string session, string ticketId, string[] party)
    {
        Return back;
        bool ownSearch = false, again = false;
        lock (_lock)
        {
            if (_return is null) return false;
            back = _return;
            if (back.AfterGame)
            {
                // The walk starts no search, so this one is the player's: the keys are left to them.
                CancelReturn();
                // Unless it comes at once: then no game was played, the lobby broke up late and this is MCC's own search.
                // Or within a few seconds of a game that was played: MCC searches the queue of that game again by itself.
                again = Environment.TickCount64 <= _autoSearchUntil;
                if (searched != back.Origin.Queue && (again || Environment.TickCount64 - back.Until <= OwnSearchWait.TotalMilliseconds) && party.SequenceEqual(back.Origin.Party))
                {
                    ownSearch = true;
                    back = _return = new Return(back.Origin, Environment.TickCount64) { Walking = true, Session = session, Ticket = ticketId };
                }
            }
            else if (back.Walking)
            {
                // The walk's own search, or the player's. Either way the Toolbox's searches start with it as usual.
                _return = null;
                if (back.ToMenu) back.Stop.Cancel(); // the player's: it must not be cancelled by a key still to come
                back.Arrived.TrySetResult();
            }
            else if (!back.ToMenu && searched == back.Origin.Queue || Environment.TickCount64 > back.Until || !party.SequenceEqual(back.Origin.Party)) _return = null;
            else
            {
                back.Walking = true;
                back.Session = session;
                back.Ticket = ticketId;
            }
        }
        if (back.AfterGame)
        {
            log($"MCC started a {searched.Name} search, so the walk back to {back.Origin.Queue.Name} after the game stopped.");
            return false;
        }
        if (!back.Walking)
        {
            log(back.ToMenu ? $"MCC's {searched.Name} search is left alone: {(party.SequenceEqual(back.Origin.Party) ? "it came too late to be the one MCC starts by itself" : "the party changed")}."
                : searched == back.Origin.Queue ? $"MCC is searching {searched.Name} again, so it is not walked back."
                : $"Not taking MCC back to {back.Origin.Queue.Name}: {(party.SequenceEqual(back.Origin.Party) ? "its next search came too late" : "the party changed")}.");
            return false;
        }
        if (back.Arrived.Task.IsCompleted)
        {
            log(back.ToMenu ? $"MCC started a {searched.Name} search while it was being taken back to its menu, so that stopped."
                : searched == back.Origin.Queue ? $"MCC is back in {searched.Name}." : $"The walk back ended up in {searched.Name} instead of {back.Origin.Queue.Name}.");
            return false;
        }
        if (ownSearch) Report($"MCC searched {searched.Name} again by itself{(again ? " after the game" : ", so that match never started")}. Taking MCC back to {back.Origin.Queue.Name}. Do not touch the controls.");
        else if (back.ToMenu) Report("MCC is searching again by itself. Taking it back to its menu. Do not touch the controls.");
        _ = Task.Run(() => ReturnAsync(back, searched));
        return true;
    }

    /// <summary>Presses MCC's menu keys to go back to the queue, and the modes, the player was searching. Never throws.</summary>
    private async Task ReturnAsync(Return back, SocialQueue from)
    {
        var origin = back.Origin;
        string modes = "";
        var path = back.ToMenu ? PathTo(from) with { CancelOnly = true } : ReturnPath(origin, out modes);
        if (origin.Party.Length > 1)
            path = path with { Party = true, PartyHere = () => { lock (_lock) return _squadMembers is null || origin.Party.All(_squadMembers.Contains); } };
        log(back.ToMenu ? $"Menu switch back from {from.Name} to MCC's menu." : $"Menu switch back from {from.Name} to {origin.Queue.Name}{modes}.");
        string? problem;
        using var stop = CancellationTokenSource.CreateLinkedTokenSource(back.Stop.Token);
        stop.CancelAfter(ReturnFor);
        try
        {
            problem = await PressMenus!(path, back.Stopped.Task, stop.Token);
            if (problem is null && !back.ToMenu && !await HappensAsync(back.Arrived.Task, MenuWait, stop.Token)) problem = "MCC did not start the new search";
        }
        catch (OperationCanceledException) when (back.Stop.IsCancellationRequested) { return; } // turned off, or a newer failure
        catch (OperationCanceledException) { problem = "it took too long"; }
        catch (Exception ex) { problem = ex.GetBaseException().Message; }
        bool usedUp;
        lock (_lock)
        {
            if (ReferenceEquals(_return, back)) _return = null;
            usedUp = _unwanted.Contains(back.Session);
        }
        if (problem is null)
        {
            // Back to a queue, the new search reports itself.
            if (back.ToMenu) Report(IdleAuto ? "MCC is back at its menu. Searching again without MCC in a moment." : "MCC is back at its menu. Turn on QUEUE to search again.");
            return;
        }
        log($"The menu switch back stopped: {problem}.");
        // The match that search found was kept from MCC and given back, so MCC now shows a search that can find nothing.
        Report(usedUp ? $"Could not cancel MCC's search: {problem}. The match it found was given back, so it will not find another. Cancel it in MCC{(back.ToMenu ? " and QUEUE carries on" : "")}."
            : back.ToMenu ? $"Could not take MCC back to its menu: {problem}. Cancel its search in MCC and QUEUE carries on."
            : $"Could not take MCC back to {origin.Queue.Name}: {problem}. Search it in MCC to queue for everything again.");
    }

    /// <summary>
    /// Where to go back to. A queue's preset ticks all its modes, so when the player searched fewer, CUSTOM gets exactly those ticked.
    /// <paramref name="modes"/> describes that for the log.
    /// </summary>
    internal MenuPath ReturnPath(SocialQueue queue, IReadOnlyCollection<string> searched, out string modes)
    {
        var path = PathTo(queue);
        modes = "";
        if (queue.Ranked || searched.Count == 0 || searched.Contains("any")) return path;
        string[] offered = [.. Options(queue).Union(searched)];
        if (!path.Custom && offered.All(searched.Contains)) return path;
        if (MenuTicks.For(offered, searched, []) is not { } tiles)
        {
            modes = ", with the Game Preset (the modes searched before cannot be ticked)";
            return path;
        }
        modes = tiles.Modes.Length == searched.Count ? $", ticking the {tiles.Modes.Length} modes searched before"
            : $", ticking {tiles.Modes.Length} of the {searched.Count} modes searched before";
        return path with { Tiles = _ => Task.FromResult<MenuTicks?>(tiles.Tiles) };
    }

    private MenuPath ReturnPath(Origin origin, out string modes) => ReturnPath(origin.Queue, origin.Modes, out modes);

    private async Task WatchConnectionAsync(string name, string queue)
    {
        await Task.Delay(ConnectWindow);
        lock (_lock)
            if (_left.Contains(name)) return;
        StopMoving();
        Report($"Connected: MCC has stayed in the {queue} match.");
    }

    /// <summary>How many matches Xbox lists the player in right now, or null if it cannot be checked yet.</summary>
    public async Task<int?> CountMatchesAsync(CancellationToken token)
    {
        string scid, xuid;
        lock (_lock) { scid = _scid; xuid = _xuid; }
        return xuid.Length == 0 ? null : (await ListMatchesAsync(scid, xuid, token)).Matches?.Count;
    }

    // One request that covers every search at once: Xbox reserves the seat before it marks the search as found.
    private async Task<(int Code, HashSet<string>? Matches)> ListMatchesAsync(string scid, string xuid, CancellationToken token)
    {
        var (code, body) = await SendSessionAsync(HttpMethod.Get,
            $"https://sessiondirectory.xboxlive.com/serviceconfigs/{scid}/sessions?xuid={xuid}&private=true&reservations=true&inactive=true",
            null, false, token);
        if (code == 204) return (code, []);
        if (code != 200) return (code, null);
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (TryParse(body)?["results"] is JsonArray results)
            foreach (var item in results)
                if (Same((string?)item?["sessionRef"]?["templateName"], MatchTemplate) &&
                    (string?)item!["sessionRef"]!["name"] is { } name) names.Add(name);
        return (code, names);
    }

    /// <summary>MCC deleted a search ticket.</summary>
    public void ObserveTicketDelete(Uri uri)
    {
        CountSearchCall(); // MCC's requests use up the same limit as the Toolbox's
        EndFor(uri.AbsolutePath[(uri.AbsolutePath.LastIndexOf('/') + 1)..]);
    }

    /// <summary>Xbox accepted a search that MCC submitted.</summary>
    public void ObserveTicketAccepted(Uri uri, string requestBody, string responseBody)
    {
        var parts = uri.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length < 4 || !Same(parts[0], "serviceconfigs") || !Same(parts[2], "hoppers")) return;
        CountSearchCall(); // MCC's requests use up the same limit as the Toolbox's
        if (TryParse(requestBody) is not { } ticket || ticket["ticketAttributes"] is not JsonObject attributes) return;
        string scid = parts[1], hopper = Uri.UnescapeDataString(parts[3]);
        string session = (string?)ticket["ticketSessionRef"]?["name"] ?? "";
        string ticketId = (string?)TryParse(responseBody)?["ticketId"] ?? session;
        lock (_lock)
        {
            (_leader, _inMatch) = ("", null); // only the leader's MCC creates searches, and never from inside a match
            _mccSearch = (session, ticketId, Environment.TickCount64);
        }

        var searched = Find(hopper, attributes);
        if (searched is not null && TryUseHeldMatch(searched, session, ticketId, attributes))
        {
            // After a switch this is often MCC's first search in that queue: its real settings replace the built ones.
            try { if (PartyOf(session) is { Length: > 0 } switched) SaveLearned(searched, attributes, switched); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
            return;
        }
        lock (_lock)
            if (_pair is { Held: true, Pressing: true, Winner: { } wanted }) log($"The menu switch ended up in {searched?.Name ?? hopper} instead of {wanted.Queue.Name}.");
        End("MCC started another search");
        if (searched is not { } queue) return; // playlists not listed here are left alone
        string[] party = PartyOf(session);
        if (party.Length == 0)
        {
            log($"Other searches skipped: MCC's {queue.Name} search session was not seen.");
            return;
        }
        SaveLearned(queue, attributes, party);
        lock (_lock)
            if (_lastCreate is not null && Same(_lastCreateName, session))
                _idleBase = new IdleBase(scid, _xuid, queue, _lastCreate.DeepClone().AsObject(), attributes.DeepClone().AsObject(),
                    (ticket["giveUpDuration"] ?? 120).ToJsonString(), party);
        SaveSearchDetails((ticket["giveUpDuration"] ?? 120).ToJsonString(), BuildOf(attributes));
        if (!Enabled || TryReturn(queue, session, ticketId, party)) return;

        var missing = new List<string>();
        var extras = BuildExtras(queue, attributes, party, missing);
        string teach = TeachText(missing, party);
        if (extras.Count == 0)
        {
            Report($"{queue.Name} only this time.{(teach.Length > 0 ? teach : party.Length > 1 ? $" No other ticked queue fits a party of {party.Length}." : " No other queue is ticked.")}");
            return;
        }

        lock (_lock)
        {
            if (!_enabled || _lastCreate is null || !Same(_lastCreateName, session)) return; // MCC already moved on
            var create = _lastCreate.DeepClone().AsObject(); // includes the seats reserved for the party
            // Without a subscription Xbox does not notify MCC about a session it did not create.
            (create["members"]?["me"]?["properties"]?["system"] as JsonObject)?.Remove("subscription");
            var pair = new Pair(scid, session, ticketId, queue)
            {
                PartyId = (string?)attributes["PartyID"] ?? "",
                Mcc = new QueueRow(queue.Name, DescribeModes(attributes), ticketId, "searching", DateTimeOffset.Now),
                Party = party,
                Extras = extras,
                Origin = new Origin(queue, [.. ModesOf(attributes)], party),
            };
            string xuid = _xuid, giveUp = (ticket["giveUpDuration"] ?? 120).ToJsonString();
            _pair = _shown = pair;
            _moving = null;
            _pairTask = Task.Run(() => RunAsync(pair, xuid, create.ToJsonString(), giveUp, teach));
        }
    }

    private void SaveLearned(SocialQueue queue, JsonObject attributes, string[] party)
    {
        var copy = attributes.DeepClone().AsObject();
        copy.Remove("PartyID");
        if (queue.Ranked) copy[LearnedParty] = PartyMark(party);
        RememberFeatured(queue, attributes);
        File.WriteAllText(learnedFile(LearnedKey(queue, party.Length)), copy.ToJsonString());
        lock (_lock) _own.Clear();
        log($"Learned MCC's {queue.Name} search settings{(party.Length > 1 ? $" for a party of {party.Length}" : "")}.");
    }

    // ── Queues MCC has not searched on this PC ───────────────────────────────
    //
    // A search names its playlist with a stamp: the playlist's number, a mark of MCC's playlist file, and MCC's version. These are the
    // same for every player on one MCC version, so they are listed here (from searches MCC made 2026-12-16 to 2026-12-21; the 4v4 one
    // was the same for three accounts in October 2026). On any other MCC version nothing is built, because a wrong stamp never matches.
    //
    // The rest of a search is the player's own. Controller and crossplay settings are copied from any queue MCC did search. The skill
    // numbers only MCC knows: until it searches the queue itself, the Toolbox sends what MCC sends where the player has no history
    // (seen in Infection, Firefight and never-played ranked playlists). MCC's own search after a switch then replaces the built settings.
    // Ranked playlists are never built: a search there carries the player's rank.
    internal const string StampBuild = "1_3528_0_0";
    private const string StampMark = "22d8402b58ba53e0";
    private const double NoHistorySkill = 0.4463690221309662;

    private static readonly Dictionary<string, string> PlaylistNumbers = new()
    {
        ["1v1"] = "986103031", ["2v2"] = "926587023", ["4v4"] = "1872501860", ["8v8"] = "1316274153", ["ffa"] = "2243229406",
        ["infection"] = "10346492", ["firefight2"] = "3720547669", ["firefight4"] = "658053715",
    };

    // The newest search to copy the player's own settings from, by whether the queue keeps controller and mouse players apart.
    private readonly Dictionary<(bool MatchesInput, int Party), JsonObject?> _own = [];

    private JsonObject? OwnSettings(SocialQueue queue, int party)
    {
        lock (_lock)
        {
            if (_own.TryGetValue((queue.MatchesInput, party), out var known)) return known;
            // Such a queue also says which of the two the player has ("Have..."), which the others never send.
            return _own[(queue.MatchesInput, party)] = All
                .Where(q => q.MatchesInput || !queue.MatchesInput)
                .SelectMany(q => new[] { LearnedKey(q, party), q.Key }.Distinct().Select(key => (Queue: q, Key: key)))
                .Select(f => (f.Queue, Seen: ReadLearned(f.Key), At: File.GetLastWriteTimeUtc(learnedFile(f.Key))))
                .Where(f => f.Seen is not null)
                .OrderByDescending(f => f.Queue.MatchesInput == queue.MatchesInput).ThenByDescending(f => f.At)
                .Select(f => f.Seen).FirstOrDefault();
        }
    }

    /// <summary>Settings for a social queue MCC has not searched on this version. Null when they cannot be built.</summary>
    private JsonObject? BuiltSettings(SocialQueue queue, int party, string build)
    {
        if (queue.Ranked || build != StampBuild || !PlaylistNumbers.TryGetValue(queue.Key, out string? number) ||
            OwnSettings(queue, party) is not { } own) return null;
        JsonArray Own(string field) => new([.. (own[field] as JsonArray ?? []).Select(v => (string?)v ?? "")
            .Where(v => v.Length > 0 && (queue.MatchesInput || !v.StartsWith("Have", StringComparison.Ordinal))).Select(v => (JsonNode)v)]);
        JsonArray devices = Own("AllowedInputDevices"), platforms = Own("AllowedPlatforms");
        if (devices.Count == 0 || platforms.Count == 0) return null;
        return new JsonObject // in the order MCC sends them
        {
            ["AllowedGameModes"] = new JsonArray([.. Options(queue).Order(StringComparer.Ordinal).Select(m => (JsonNode)m)]),
            ["AllowedInputDevices"] = devices,
            ["AllowedPlatforms"] = platforms,
            ["AverageGroupSkillLevel"] = 1,
            ["AverageGroupSkillPercentile"] = NoHistorySkill,
            ["GameMode"] = $"{number}-$MATCH_COMPOSER_CAP-default-{StampMark}-{StampBuild}",
            ["IsFullTeam"] = 0,
            ["MaxGroupSkillLevel"] = 1,
            ["MaxGroupSkillPercentile"] = NoHistorySkill,
            ["MaxRecommendedMatchmakingSetPoint"] = 1,
            ["MinGroupSkillLevel"] = 1,
            ["MinGroupSkillPercentile"] = NoHistorySkill,
            ["MinRecommendedMatchmakingSetPoint"] = 1,
            ["RecommendedMatchmakingSetPoint"] = 1,
        };
    }

    // MCC's version as far as it is known without a search of its own.
    private string KnownBuild()
    {
        lock (_lock) return _clientVersion.Length > 0 ? _clientVersion : (string?)SearchBase()?["build"] is { Length: > 0 } saved ? saved : StampBuild;
    }

    /// <summary>False on a PC where MCC has never searched with the Toolbox running: one search of any queue is needed first.</summary>
    public bool SearchedBefore => All.Any(q => File.Exists(learnedFile(q.Key)));

    /// <summary>
    /// The Toolbox's searches for every ticked queue the party fits: MCC's own settings for each queue it has searched, built ones for
    /// the rest. <paramref name="mcc"/> is the queue MCC searches itself (left out), or null while it waits at its menu.
    /// <paramref name="missing"/> gets the queues that MCC has to search once first.
    /// </summary>
    private List<Extra> BuildExtras(SocialQueue? mcc, JsonObject attributes, string[] party, List<string> missing, string? build = null)
    {
        var extras = new List<Extra>();
        var selected = Selected;
        build ??= BuildOf(attributes);
        foreach (var other in All.Where(q => q != mcc && selected.Contains(q.Key) && q.MaxParty >= party.Length))
        {
            var learned = LoadLearned(other, party.Length);
            if (learned is null || BuildOf(learned) != build || other.Ranked && (string?)learned[LearnedParty] != PartyMark(party))
                learned = BuiltSettings(other, party.Length, build);
            if (learned is null)
            {
                missing.Add(other.Name);
                continue;
            }
            if (ChosenModes(other, learned) is not { } modes) continue;
            learned.Remove(LearnedParty);
            learned["AllowedGameModes"] = modes;
            // MCC's real settings for that queue, but this search's party. Input and crossplay follow this search too,
            // unless one queue separates controller and mouse players and the other does not: then they are not alike.
            // Without a search of MCC's own, each queue keeps the input and crossplay MCC last sent for it.
            string[] shared = mcc is not null && other.MatchesInput == mcc.MatchesInput && other.Ranked == mcc.Ranked
                ? ["PartyID", "AllowedInputDevices", "AllowedPlatforms"] : ["PartyID"];
            foreach (string field in shared)
                if (attributes[field] is { } value) learned[field] = value.DeepClone();
            var extra = new Extra(other, learned) { Row = new QueueRow(other.Name, DescribeModes(learned), "", "waiting") };
            extra.Row = extra.Row with { Ticket = extra.Session };
            extras.Add(extra);
        }
        return extras;
    }

    private static string TeachText(List<string> missing, string[] party) => missing.Count == 0 ? ""
        : $" Not included: {Listed(missing)}. Search {(missing.Count > 1 ? "each" : "it")} once in MCC{(party.Length > 1 ? " with this party" : "")} so the Toolbox can learn it.";

    // ── Searching while MCC waits at its menu ────────────────────────────────

    /// <summary>
    /// MCC's newest search this session, as it sent it: the Toolbox copies this to search without MCC. It names the party and the seats
    /// reserved for the friends, so it only fits while the party is the same.
    /// </summary>
    // Queue: the queue MCC last searched, or null when built without one (then the first queue searched names it).
    // Build: the MCC version the searches must name, when Attributes come from no search of MCC's.
    private sealed record IdleBase(string Scid, string Xuid, SocialQueue? Queue, JsonObject Create, JsonObject Attributes, string GiveUp, string[] Party, string? Build = null);

    private IdleBase? _idleBase;

    // ── What a search without MCC is made from, kept between runs ───────────
    //
    // A search needs MCC's ticket-session document (the account, the server latencies MCC measured, and a reserved seat for each friend),
    // the party's ID and the players in the party. The document is saved from every search MCC makes and its latencies are refreshed
    // from every match MCC plays, so MCC has to search once on a PC, not once per run. The party's ID and players come from the squad
    // session, which MCC writes whenever the party changes and which the Toolbox can also read for itself.

    private const string SearchBaseKey = "search-base";
    private JsonObject? _searchBase;
    private bool _searchBaseRead;

    // Call under _lock.
    private JsonObject? SearchBase()
    {
        if (_searchBaseRead) return _searchBase;
        _searchBaseRead = true;
        try { _searchBase = TryParse(File.ReadAllText(learnedFile(SearchBaseKey))) as JsonObject; }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        return _searchBase;
    }

    private void WriteSearchBase(JsonObject saved)
    {
        try { File.WriteAllText(learnedFile(SearchBaseKey), saved.ToJsonString()); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { log($"Search details could not be saved: {ex.Message}"); }
    }

    // MCC created a ticket session: keep its document without anything that belongs to this one search.
    private void SaveSearchBase(JsonObject root)
    {
        var create = root.DeepClone().AsObject();
        if (create["members"] is not JsonObject members || members["me"]?["properties"]?["system"] is not JsonObject system) return;
        system.Remove("subscription");
        system.Remove("connection");
        JsonNode? seat = null;
        foreach (var (key, member) in members.ToList())
        {
            if (key == "me") continue;
            seat ??= member?.DeepClone(); // every friend's seat looks the same apart from the xuid
            members.Remove(key);
        }
        JsonObject saved;
        lock (_lock)
        {
            var old = SearchBase();
            saved = new JsonObject
            {
                ["scid"] = _scid,
                ["giveUp"] = (string?)old?["giveUp"],
                ["build"] = (string?)old?["build"],
                ["create"] = create,
                ["seat"] = seat ?? old?["seat"]?.DeepClone(),
            };
            _searchBase = saved;
        }
        WriteSearchBase(saved);
    }

    // MCC's newest server latencies, from a match it is in.
    private void RefreshLatencies(JsonObject pings)
    {
        JsonObject saved;
        lock (_lock)
        {
            if (SearchBase()?["create"]?["members"]?["me"]?["properties"]?["system"] is not JsonObject system ||
                JsonNode.DeepEquals(system["serverMeasurements"], pings)) return;
            system["serverMeasurements"] = pings.DeepClone();
            saved = _searchBase!;
        }
        WriteSearchBase(saved);
    }

    private void SaveSearchDetails(string giveUp, string build)
    {
        JsonObject saved;
        lock (_lock)
        {
            if (SearchBase() is not { } kept || (string?)kept["giveUp"] == giveUp && (string?)kept["build"] == build) return;
            (kept["giveUp"], kept["build"]) = (giveUp, build);
            saved = kept;
        }
        WriteSearchBase(saved);
    }

    // MCC wrote its squad's properties, which carry the party's ID.
    private void NotePartyId(string name, JsonNode root, Uri uri)
    {
        if ((string?)root["properties"]?["custom"]?["halo_squad_session_id"] is not { Length: > 0 } id) return;
        lock (_lock)
        {
            (_partyId, _partyIdOf) = (id, name);
            if ((string?)root["properties"]?["custom"]?["client_version"] is { Length: > 0 } version) _clientVersion = version;
            if (_scid.Length == 0) _scid = uri.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries)[1];
        }
    }

    // The party's ID for the squad MCC is in now, or "" when not known. Call under _lock.
    private string CurrentPartyId() => _partyId.Length > 0 && (_squad.Length == 0 || Same(_partyIdOf, _squad)) ? _partyId : "";

    /// <summary>
    /// What a search without MCC is made from right now (call under _lock): MCC's newest search when this same party made it, otherwise
    /// the saved document with a seat for each friend. Null, with the reason, when something is still missing.
    /// </summary>
    private IdleBase? CurrentBase(out string? problem)
    {
        problem = null;
        string partyId = CurrentPartyId();
        string[]? party = _squadMembers is { } squad ? [.. squad.Order()] : null;
        if (_idleBase is { } last && (party is null || last.Party.SequenceEqual(party)))
        {
            string lastId = (string?)last.Attributes["PartyID"] ?? "";
            if (partyId.Length == 0 || partyId == lastId) return last;
            var attributes = last.Attributes.DeepClone().AsObject();
            attributes["PartyID"] = partyId;
            return last with { Attributes = attributes };
        }

        const string once = "Search any queue once in MCC (start, then cancel). The Toolbox keeps what it needs from that, so it is only needed once.";
        if (SearchBase() is not { } saved || saved["create"] is not JsonObject create || (string?)saved["scid"] is not { Length: > 0 } scid)
        {
            problem = once;
            return null;
        }
        string me = (string?)create["members"]?["me"]?["constants"]?["system"]?["xuid"] ?? "";
        party ??= _xuid.Length > 0 ? [_xuid] : _squadMe.Length > 0 ? [_squadMe] : null;
        if (party is null || partyId.Length == 0 || _connection.Length == 0)
        {
            problem = "Waiting to see MCC's party. Open MCC's multiplayer menu.";
            return null;
        }
        if (!party.Contains(me))
        {
            problem = $"MCC is signed in to a different account than when it last searched. {once}";
            return null;
        }
        create = create.DeepClone().AsObject();
        var members = (JsonObject)create["members"]!;
        int seat = 0;
        foreach (string friend in party.Where(x => x != me))
        {
            if (saved["seat"]?.DeepClone() is not JsonObject reserved || reserved["constants"]?["system"] is not JsonObject system)
            {
                problem = "Search any queue once in MCC with a party (start, then cancel). The Toolbox keeps what it needs from that, so it is only needed once.";
                return null;
            }
            system["xuid"] = friend;
            members[$"reserve_{seat++}"] = reserved;
        }
        string build = _clientVersion.Length > 0 ? _clientVersion : (string?)saved["build"] ?? "";
        return new IdleBase(scid, me, null, create, new JsonObject { ["PartyID"] = partyId }, (string?)saved["giveUp"] ?? "120", party, build);
    }

    /// <summary>
    /// Reads the squad MCC is in straight from Xbox, for when the Toolbox was opened after MCC and has not seen the party yet.
    /// </summary>
    private async Task LookUpPartyAsync(CancellationToken token)
    {
        string scid, xuid;
        lock (_lock)
        {
            if (CurrentPartyId().Length > 0 && _squadMembers is not null && _connection.Length > 0) return;
            scid = _scid.Length > 0 ? _scid : (string?)SearchBase()?["scid"] ?? "";
            xuid = _xuid.Length > 0 ? _xuid : _squadMe.Length > 0 ? _squadMe
                : (string?)SearchBase()?["create"]?["members"]?["me"]?["constants"]?["system"]?["xuid"] ?? "";
        }
        if (scid.Length == 0 || xuid.Length == 0) return;
        var (code, body) = await SendSessionAsync(HttpMethod.Get,
            $"https://sessiondirectory.xboxlive.com/serviceconfigs/{scid}/sessions?xuid={xuid}&private=true", null, false, token);
        if (code != 200 || TryParse(body)?["results"] is not JsonArray results) return;
        var squads = results.Where(r => Same((string?)r?["sessionRef"]?["templateName"], SquadTemplate))
            .Select(r => (string?)r!["sessionRef"]!["name"]).OfType<string>().ToList();
        if (squads.Count != 1) return; // none, or old ones still listed: wait for MCC to write its squad instead
        string url = SessionUrl(scid, SquadTemplate, squads[0]);
        var (got, squad) = await SendSessionAsync(HttpMethod.Get, url, null, false, token);
        if (got != 200) return;
        lock (_lock)
        {
            if (_xuid.Length == 0 && _squadMe.Length == 0) _squadMe = xuid;
            if (_scid.Length == 0) _scid = scid;
        }
        ObserveSquad(new Uri(url), squad);
    }
    private string _connection = ""; // MCC's newest notification connection; Xbox only keeps a search member active with a live one

    /// <summary>Searches that ran at least this long and ended without a match start again by themselves. Shortened by the tests.</summary>
    internal TimeSpan IdleRestartAfter { get; init; } = TimeSpan.FromSeconds(30);

    /// <summary>The Toolbox is searching while MCC waits at its menu.</summary>
    public bool IdleSearching { get { lock (_lock) return _pair is { Idle: true }; } }

    /// <summary>
    /// Searches every ticked queue as the Toolbox's own searches while MCC waits at its menu. When one finds a match, the seat is held
    /// and MCC is walked to that queue (or the player is asked to search it), and MCC's search there is given the held match.
    /// Returns why it cannot start, or null once it has started.
    /// </summary>
    public string? StartIdle()
    {
        IdleBase? from = null;
        string? problem;
        lock (_lock)
        {
            problem = !_enabled ? "Turn on QUEUE first."
                : _leader.Length > 0 ? "Only the party leader can search."
                : _pair is { Idle: true } ? "Already searching without MCC."
                : _pair is not null || _mccSearch is { } own && Environment.TickCount64 - own.At < MccSearchLasts.TotalMilliseconds ? "MCC is searching. Cancel its search first."
                : _inMatch is not null ? "MCC is in a match."
                : null;
            if (problem is null) from = CurrentBase(out problem);
        }
        if (problem is not null) return problem;
        var missing = new List<string>();
        var extras = BuildExtras(null, from!.Attributes, from.Party, missing, from.Build);
        string teach = TeachText(missing, from.Party);
        if (extras.Count == 0)
            return teach.Length > 0 ? teach.Trim() : from.Party.Length > 1 ? $"No ticked queue fits a party of {from.Party.Length}." : "Tick the queues you want.";
        bool built = @from.Queue is null;
        if (built) @from = @from with { Queue = extras[0].Queue }; // only names the searches in the log and the panel

        lock (_lock)
        {
            if (!_enabled || _pair is not null || _mccSearch is not null) return "MCC started a search in the meantime.";
            var create = from.Create.DeepClone().AsObject(); // includes the seats reserved for the party
            if (create["members"]?["me"]?["properties"]?["system"] is JsonObject system)
            {
                // Without a subscription Xbox does not notify MCC about a session it did not create.
                system.Remove("subscription");
                if (_connection.Length > 0) system["connection"] = _connection;
            }
            var pair = new Pair(from.Scid, "", "", from.Queue!)
            {
                Idle = true,
                PartyId = (string?)from.Attributes["PartyID"] ?? "",
                Mcc = new QueueRow("MCC", "", "", "waiting"), // not shown until MCC is switched to the queue that found a match
                Party = from.Party,
                Extras = extras,
                Origin = new Origin(from.Queue!, [], from.Party),
            };
            pair.MccStopped.TrySetResult(); // there is no search of MCC's to cancel before a switch
            CancelReturn();
            _pair = _shown = pair;
            _moving = null;
            _pairTask = Task.Run(() => RunAsync(pair, from.Xuid, create.ToJsonString(), from.GiveUp, teach));
        }
        log($"Searching without MCC, {(built ? "from the saved search details" : $"from MCC's last {from.Queue!.Name} search")}{(from.Party.Length > 1 ? $" as a party of {from.Party.Length}" : "")}.");
        Report($"Searching.{teach}"); // the rows already name the queues
        return null;
    }

    /// <summary>Ends the searches StartIdle began. A match already being handed to MCC is not stopped.</summary>
    public void StopIdle()
    {
        lock (_lock)
            if (_pair is not { Idle: true, HandingOff: false }) return;
        End("stopped on the Toolbox");
    }

    // ── The toggle: search without MCC whenever it sits at its menu ──────────

    // Shortened by the tests.
    internal TimeSpan IdleLook { get; init; } = TimeSpan.FromMilliseconds(500);
    /// <summary>
    /// How long MCC must have been idle before the Toolbox searches. MCC searches again by itself about 1 s after a failed connection,
    /// and that search must win.
    /// </summary>
    internal TimeSpan IdleSettle { get; init; } = TimeSpan.FromSeconds(3);
    /// <summary>After a start that could not happen, or searches that ended at once or a switch that failed.</summary>
    internal TimeSpan IdleRetry { get; init; } = TimeSpan.FromSeconds(30);

    private CancellationTokenSource? _idleLoop;
    private long _idleBackoffUntil;
    // MCC's own search while it lasts. A search older than its give-up time is no longer believed, in case its end was missed.
    private (string Session, string Ticket, long At)? _mccSearch;
    private static readonly TimeSpan MccSearchLasts = TimeSpan.FromSeconds(150);

    /// <summary>
    /// While on, the Toolbox searches without MCC every time MCC sits at its menu: not searching, not in a match, and nothing being walked.
    /// A search started in MCC still takes over, and when it ends the Toolbox starts again. Not saved: it starts off each time.
    /// </summary>
    public bool IdleAuto
    {
        get { lock (_lock) return _idleLoop is not null; }
        set
        {
            lock (_lock)
            {
                if (value == (_idleLoop is not null)) return;
                if (value)
                {
                    var loop = _idleLoop = new CancellationTokenSource();
                    _idleBackoffUntil = 0;
                    _ = Task.Run(() => IdleLoopAsync(loop.Token));
                }
                else
                {
                    _idleLoop!.Cancel();
                    _idleLoop = null;
                }
            }
            log(value ? "Search without MCC turned on: it searches whenever MCC sits at its menu." : "Search without MCC turned off.");
            if (!value) StopIdle();
        }
    }

    private const string OnFindGame = "Waiting: MCC is still on FIND GAME. Go back to its menu, or let it search.";

    private void Backoff()
    {
        lock (_lock) _idleBackoffUntil = Environment.TickCount64 + (long)IdleRetry.TotalMilliseconds;
    }

    private async Task IdleLoopAsync(CancellationToken token)
    {
        long readySince = 0;
        string said = "";
        try
        {
            while (true)
            {
                await Task.Delay(IdleLook, token);
                long now = Environment.TickCount64;
                bool ready;
                lock (_lock)
                {
                    if (_mccSearch is { } own && now - own.At > MccSearchLasts.TotalMilliseconds) _mccSearch = null;
                    if (_return is { ToMenu: true, Walking: false } waiting && now > waiting.Until) _return = null; // MCC did not search by itself
                    ready = _enabled && _pair is null && _inMatch is null && _return is null && _mccSearch is null && _leader.Length == 0 && now >= _idleBackoffUntil;
                }
                if (!ready)
                {
                    readySince = 0;
                    if (said == OnFindGame) said = ""; // the next time it waits there, that is said again
                    continue;
                }
                if (readySince == 0) readySince = now;
                if (now - readySince < IdleSettle.TotalMilliseconds) continue;
                if (LookAtMenu is { } look && await look() == MenuPage.Searching)
                {
                    // Looked at again every turn: it starts as soon as MCC is back at its menu, and stands aside if MCC searches.
                    if (said == OnFindGame) continue;
                    said = OnFindGame;
                    log("MCC is not searching, but it is still on its FIND GAME screen, so no search is started yet.");
                    Report(OnFindGame);
                    continue;
                }
                token.ThrowIfCancellationRequested();
                readySince = 0;
                try { await LookUpPartyAsync(token); }
                catch (Exception ex) when (ex is not OperationCanceledException) { log($"MCC's party could not be read: {ex.GetBaseException().Message}"); }
                if (StartIdle() is not { } problem)
                {
                    said = "";
                    continue;
                }
                lock (_lock) _idleBackoffUntil = now + (long)IdleRetry.TotalMilliseconds;
                if (problem == said) continue; // said once is enough; it is tried again quietly
                said = problem;
                Report($"Search without MCC is waiting: {problem}");
            }
        }
        catch (OperationCanceledException) { }
        catch (Exception ex) { log($"Search without MCC stopped after an error: {ex.GetBaseException().Message}"); }
    }

    /// <summary>A game MCC joined from the menu has ended: QUEUE, while on, searches again from there.</summary>
    private void SearchAgainAfterIdleGame() =>
        Report(IdleAuto ? "Game over. Searching again without MCC once it has sat at its menu for a moment." : "Game over. Turn on QUEUE to search again.");

    /// <summary>The match waiting for MCC to be switched, with the time left. Automatic while the Toolbox presses the keys.</summary>
    public (string Queue, string Match, double SecondsLeft, bool Automatic)? Held
    {
        get
        {
            lock (_lock)
                return _pair is { Held: true, Winner: { } winner } pair
                    ? (winner.Queue.Name, PossibleModes(pair, winner), Math.Max(0, SwitchWaitFor(pair).TotalSeconds - (Environment.TickCount64 - pair.HeldSince) / 1000.0), pair.Pressing) : null;
        }
    }

    private Pair? _moving;
    private (string Queue, string Instead, long At)? _ownMatch;

    /// <summary>
    /// For a few seconds after MCC's own search, started to take a held match, found a different match first: its queue, and what the
    /// held match would have been (may be empty).
    /// </summary>
    public (string Queue, string Instead)? OwnMatch
    {
        get { lock (_lock) return _ownMatch is { } own && Environment.TickCount64 - own.At < LobbyTime.TotalMilliseconds ? (own.Queue, own.Instead) : null; }
    }

    /// <summary>The held match MCC is being moved into, from its new search until it has connected or failed.</summary>
    public (string Queue, string Match)? Moving
    {
        get { lock (_lock) return _moving is { Winner: { } winner } pair && (pair.Joined.Task.IsCompleted || !pair.Stop.IsCancellationRequested)
            ? (winner.Queue.Name, PossibleModes(pair, winner)) : null; }
    }

    private void StopMoving()
    {
        lock (_lock) _moving = null;
    }

    // MCC is now searching the queue the Toolbox holds a match for, so its new search gets that match.
    private bool TryUseHeldMatch(SocialQueue queue, string session, string ticketId, JsonObject attributes)
    {
        bool sameParty;
        string match;
        string[] party = PartyOf(session);
        lock (_lock)
        {
            if (_pair is not { Held: true, Winner: { } winner } pair || queue != winner.Queue ||
                !pair.Party.SequenceEqual(party)) return false; // the held seats are for exactly the players who were searching
            pair.Held = false;
            _moving = pair;
            pair.MccQueue = winner.Queue;
            pair.MccSession = session;
            pair.MccTicket = ticketId;
            pair.HandingOff = true; // MCC's first read already gets the held match
            pair.Mcc = pair.Mcc with { Name = winner.Queue.Name, Modes = "", Ticket = ticketId, State = "getting the held match" };
            pair.Switched.TrySetResult();
            sameParty = pair.PartyId == ((string?)attributes["PartyID"] ?? "");
            pair.MccModes = [.. ModesOf(attributes)];
            match = PossibleModes(pair, winner);
            NoteMatch(winner.Target, OneLine(match));
        }
        log(sameParty ? "MCC switched queue." : "MCC switched queue, but its party ID changed, so the held seat may not be recognised.");
        // Shows over time whether the modes ticked in MCC matter, or only the queue.
        if (match.Length > 0) log($"The match can be {OneLine(match)}. MCC searched {OneLine(DescribeModes(attributes))}.");
        return true;
    }

    // The players MCC put in the search it just created: itself plus a reserved seat for each friend. Empty if not seen.
    private string[] PartyOf(string session)
    {
        lock (_lock)
            return _lastCreate?["members"] is JsonObject members && Same(_lastCreateName, session)
                ? [.. members.Select(m => (string?)m.Value?["constants"]?["system"]?["xuid"] ?? "").Where(x => x.Length > 0).Order()] : [];
    }

    private TimeSpan SwitchWaitFor(Pair pair) => pair.Party.Length > 1 ? SwitchWait + PartyExtra : SwitchWait;

    private async Task<bool> WaitForSwitchAsync(Pair pair, Extra winner, CancellationToken stop)
    {
        MenuPath? Path()
        {
            if (!AutoSwitch || PressMenus is null) return null;
            var to = PathTo(winner.Queue);
            if (pair.Party.Length > 1)
                to = to with { Party = true, PartyHere = () => { lock (_lock) return _squadMembers is null || pair.Party.All(_squadMembers.Contains); } };
            if (!winner.Queue.Ranked)
                to = to with
                {
                    Tiles = async token =>
                    {
                        await HappensAsync(pair.Described.Task, DescribeWait, token);
                        lock (_lock) return TilesFor(pair, winner)?.Tiles;
                    },
                };
            return to;
        }
        var path = Path();
        lock (_lock)
        {
            stop.ThrowIfCancellationRequested();
            pair.Held = true;
            pair.Pressing = path is not null;
            pair.HeldSince = Environment.TickCount64;
        }
        using var pressing = CancellationTokenSource.CreateLinkedTokenSource(stop);
        var presses = Task.CompletedTask;
        if (path is null) AskPlayer(pair, winner.Queue.Name);
        else presses = Task.Run(() => PressOrAskAsync(pair, winner.Queue.Name, path, pressing.Token));
        if (!winner.Queue.Ranked) _ = DescribeMatchAsync(pair, winner, stop); // the player already knows the queue, so this must not delay it
        try
        {
            // Auto-switch ticked while the player is being asked: the menus are pressed for this match too, as long as at least half of
            // the time is left (a walk takes about 4 s, and one cut short would leave MCC between menus).
            long wait = (long)SwitchWaitFor(pair).TotalMilliseconds, until = pair.HeldSince + wait;
            while (true)
            {
                long left = until - Environment.TickCount64;
                if (left <= 0) break;
                bool late = path is null && left >= wait / 2;
                if (await HappensAsync(pair.Switched.Task, TimeSpan.FromMilliseconds(late ? Math.Min(left, Math.Min(LateLook.TotalMilliseconds, wait / 10.0)) : left), stop)) break;
                if (!late || Path() is not { } now || until - Environment.TickCount64 < wait / 2) continue;
                lock (_lock)
                {
                    if (!pair.Held || pair.Switched.Task.IsCompleted) break;
                    pair.Pressing = true;
                }
                path = now;
                log("Auto-switch was turned on while the match was held: the menus are pressed for it.");
                presses = Task.Run(() => PressOrAskAsync(pair, winner.Queue.Name, now, pressing.Token));
            }
            lock (_lock)
            {
                pair.Held = pair.Pressing = false;
                return pair.Switched.Task.IsCompleted;
            }
        }
        finally
        {
            pressing.Cancel();
            _ = presses; // ends by itself; MCC's new search must not wait for it
        }
    }

    private void AskPlayer(Pair pair, string queue)
    {
        SwitchRequested?.Invoke(queue);
        double left = Math.Max(0, SwitchWaitFor(pair).TotalSeconds - (Environment.TickCount64 - pair.HeldSince) / 1000.0);
        Report($"{queue} FOUND. In MCC, {(pair.Idle ? "" : "cancel and ")}search {queue} within {left:0} seconds.");
    }

    /// <summary>Switches MCC with its own menu keys. If that does not work, the player is asked for the time that is left. Never throws.</summary>
    private async Task PressOrAskAsync(Pair pair, string queue, MenuPath path, CancellationToken stop)
    {
        Report($"{queue} FOUND. Switching MCC to it. Do not touch the controls.");
        log(pair.Idle ? $"Menu switch from MCC's menu to {queue}." : $"Menu switch from {pair.MccQueue.Name} to {queue}.");
        string? problem;
        try
        {
            problem = await PressMenus!(path, pair.MccStopped.Task, stop);
            if (problem is null && !await HappensAsync(pair.Switched.Task, MenuWait, stop)) problem = "MCC did not start the new search";
        }
        catch (OperationCanceledException) { return; }
        catch (Exception ex) { problem = ex.GetBaseException().Message; }
        lock (_lock)
        {
            if (!pair.Held || stop.IsCancellationRequested) return;
            pair.Pressing = false;
        }
        if (problem is null) return;
        log($"The menu switch stopped: {problem}.");
        AskPlayer(pair, queue);
    }

    /// <summary>What to tick so that MCC can only pick modes the player chose. Null when the queue's preset cannot pick any other either.</summary>
    private (MenuTicks Tiles, string[] Modes)? TilesFor(Pair pair, Extra winner)
    {
        string[] chosen = [.. ModesOf(winner.Attributes)], accepted = pair.Accepted ?? [];
        if (chosen.Contains("any")) return null;
        string[] offered = [.. Options(winner.Queue).Union(chosen)];
        bool presetIsRight = !PathTo(winner.Queue).Custom && offered.All(m => chosen.Contains(m) || accepted.Length > 0 && !accepted.Contains(m));
        return presetIsRight ? null : MenuTicks.For(offered, chosen, accepted);
    }

    /// <summary>
    /// The games and modes the held match can turn out to be, or empty when not known. MCC picks from what it has ticked itself, not from
    /// what the Toolbox searched: on 2026-12-16 a seat for Reach Big Guns and Snipers became ODST Score Attack, which MCC's preset and the
    /// other player both allowed.
    /// </summary>
    private string PossibleModes(Pair pair, Extra winner)
    {
        if (pair.Accepted is not { } accepted || winner.Queue.Ranked) return "";
        string[] toolbox = [.. ModesOf(winner.Attributes)];
        string[] mcc = pair.MccModes is { } searched && !searched.Contains("any") ? searched
            : pair.MccModes is null && pair.Pressing && TilesFor(pair, winner) is { } tiles ? tiles.Modes
            : pair.MccModes is not null || pair.Pressing && !PathTo(winner.Queue).Custom ? [.. Options(winner.Queue)] : toolbox; // a preset ticks everything
        string[] possible = accepted.Length == 0 ? mcc : [.. mcc.Intersect(accepted)];
        if (possible.Length == 0) possible = accepted.Length == 0 ? toolbox : [.. toolbox.Intersect(accepted)];
        return DescribeModes(new JsonObject { ["AllowedGameModes"] = new JsonArray([.. possible.Select(m => (JsonNode)m)]) });
    }

    // Every seat in a match lists the modes its player accepted, so the match can only be one they all share.
    private async Task DescribeMatchAsync(Pair pair, Extra winner, CancellationToken stop)
    {
        try
        {
            for (int attempt = 0; attempt < 3; attempt++)
            {
                if (attempt > 0) await Task.Delay(RetryInterval, stop);
                var (code, body) = await SendSessionAsync(HttpMethod.Get, SessionUrl(pair.Scid, MatchTemplate, winner.Target!), null, false, stop);
                if (code != 200 || TryParse(body)?["members"] is not JsonObject members) continue;
                string[]? shared = null;
                foreach (var (_, member) in members)
                    if (!pair.Party.Contains((string?)member?["constants"]?["system"]?["xuid"]) && member?["constants"]?["custom"]?["matchmakingResult"]?["ticketAttrs"] is JsonObject seat &&
                        ModesOf(seat).ToArray() is { Length: > 0 } accepted && !accepted.Contains("any")) shared = shared is null ? accepted : [.. shared.Intersect(accepted)];
                if (shared is { Length: 0 }) return;
                string match;
                bool pressing;
                lock (_lock)
                {
                    pair.Accepted = shared ?? [];
                    match = PossibleModes(pair, winner);
                    NoteMatch(winner.Target, OneLine(match));
                    pair.Described.TrySetResult();
                    if (!pair.Held || match.Length == 0) return;
                    pressing = pair.Pressing;
                }
                Report(pressing ? $"{winner.Queue.Name} FOUND: {OneLine(match)}. Switching MCC to it. Do not touch the controls."
                    : $"{winner.Queue.Name} FOUND. In MCC, {(pair.Idle ? "" : "cancel and ")}search {winner.Queue.Name}: {OneLine(match)}.");
                return;
            }
            log("Could not read which mode the match is.");
        }
        catch (OperationCanceledException) { }
        catch (Exception ex) { log($"Could not read which mode the match is: {ex.GetBaseException().Message}"); }
    }

    private static string OneLine(string modes) => modes.Replace("\n", "; ");

    /// <summary>Called with every ticket-session document Xbox sends MCC; returns what MCC should receive.</summary>
    public string RewriteSessionResponse(Uri uri, string body)
    {
        if (!TryParseSession(uri, out string template, out string name) || !Same(template, TicketTemplate)) return body;
        Pair mccWon;
        string? ownInstead = null, giveBack = null;
        string scid = "", announced = "";
        lock (_lock)
        {
            // A search MCC started by itself, after a match it could not connect to or after a game, is being cancelled with its own
            // menu keys. That takes a moment, and the search can find a match first (2026-12-22 15:46: the first Escape was not taken,
            // and 2 s later MCC was in a match of a queue nobody chose). MCC is not told about such a match, and its seat is given back.
            bool cancelling = _return is { Walking: true } back && Same(back.Session, name) && !back.Stopped.Task.IsCompleted;
            if ((cancelling || _unwanted.Contains(name)) && TryParse(body) is { } read &&
                read["servers"]?["matchmaking"]?["properties"]?["system"] is JsonObject system && (string?)system["status"] == "found")
            {
                string? unwanted = (string?)system["targetSessionRef"]?["name"];
                system["status"] = "searching";
                system.Remove("targetSessionRef");
                if (_unwanted.Add(name))
                {
                    log($"MCC's own search found a match ({unwanted}) while it was being cancelled. MCC is not joined to it, and the seat is given back.");
                    string from = _scid;
                    if (unwanted is not null) _ = StepAsync("give back the seat of MCC's own search", () => LeaveAsync(from, MatchTemplate, unwanted));
                }
                return read.ToJsonString();
            }
            if (_pair is not { } pair || !Same(pair.MccSession, name) || TryParse(body) is not { } root) return body;

            bool delivered = pair.Delivered.Task.IsCompleted;
            bool found = (string?)root["servers"]?["matchmaking"]?["properties"]?["system"]?["status"] == "found";
            // MCC was switched for the announced match, so that is what it gets, even when its own new search found another one first
            // (2026-12-19: told H3 Zone Control, played H2 BR). The other one is given back.
            bool force = !delivered && found && pair.HandingOff && pair.Winner?.Found is not null;
            if (force && (string?)root["servers"]?["matchmaking"]?["properties"]?["system"]?["targetSessionRef"]?["name"] is { } own && !Same(own, pair.Winner!.Target))
            {
                giveBack = own;
                scid = pair.Scid;
                announced = PossibleModes(pair, pair.Winner);
            }
            if (delivered || pair.HandingOff && (!found || force))
            {
                // MCC also reads which queue the match came from (ticketHopperName), so it must get everything Xbox
                // said about the Toolbox's search. Only changing the match left MCC holding a 4v4 match labelled 8v8.
                string before = QueueLabel(root);
                foreach (string part in new[] { "servers", "properties" })
                    if (pair.Winner?.Found?[part] is { } real) root[part] = real.DeepClone();
                if (pair.Delivered.TrySetResult()) log($"Told MCC: match found. Queue label changed from {before} to {QueueLabel(root)}.");
                if (giveBack is not null)
                {
                    log($"MCC's own search had found another match ({giveBack}). It gets the announced one instead, and that seat is given back.");
                    _ = StepAsync("give back MCC's own seat", () => LeaveAsync(scid, MatchTemplate, giveBack));
                }
                return root.ToJsonString();
            }
            if (!found)
            {
                if (pair.Mcc.State == "searching") pair.Mcc = pair.Mcc with { ConfirmedAt = DateTimeOffset.Now };
                return body;
            }

            // MCC's own search won, even if a handoff had just begun.
            if (pair.Winner is { } held && pair.Switched.Task.IsCompleted)
            {
                // Its new search in the held match's queue found another match first (2026-12-19: told H3 Zone Control, played H2 BR).
                _ownMatch = (pair.MccQueue.Name, PossibleModes(pair, held), Environment.TickCount64);
                ownInstead = _ownMatch.Value.Instead;
                NoteMatch(held.Target, result: "Seat given back: MCC found another match first");
            }
            // What MCC searched is all that is known about a match it found itself.
            string ownModes = pair.MccQueue.Ranked ? "" : pair.MccModes is { } searched
                ? DescribeModes(new JsonObject { ["AllowedGameModes"] = new JsonArray([.. searched.Select(m => (JsonNode)m)]) }) : pair.Mcc.Modes;
            NoteFound((string?)root["servers"]?["matchmaking"]?["properties"]?["system"]?["targetSessionRef"]?["name"], pair.MccQueue.Name, OneLine(ownModes));
            pair.HandingOff = false;
            pair.Mcc = pair.Mcc with { State = "found", ConfirmedAt = DateTimeOffset.Now };
            MarkCancelled(pair.Extras);
            _pair = null;
            mccWon = pair;
        }
        mccWon.Stop.Cancel();
        Report(ownInstead is null ? $"{mccWon.MccQueue.Name} matched first in MCC. The other searches were cancelled."
            : $"MCC's own {mccWon.MccQueue.Name} search found a different match first, so that is the one you are joining{(ownInstead.Length > 0 ? $", not {OneLine(ownInstead)}" : "")}. MCC picks its mode from what it has ticked. The held seat was given back.");
        return body;
    }

    // ── The Toolbox's searches ───────────────────────────────────────────────

    private async Task RunAsync(Pair pair, string xuid, string create, string giveUp, string teach)
    {
        var stop = pair.Stop.Token;
        using var starting = CancellationTokenSource.CreateLinkedTokenSource(stop);
        var starts = Task.CompletedTask;
        var losers = new List<Task>();
        long began = Environment.TickCount64;
        bool again = false; // from the menu: the searches ran out without a match, so they start over
        try
        {
            var before = pair.Extras.Count > 1 ? (await ListMatchesAsync(pair.Scid, xuid, stop)).Matches ?? [] : [];
            starts = StartSearchesAsync(pair, create, giveUp, teach, starting.Token);
            var winner = await WaitForMatchAsync(pair, xuid, before, starts, stop);
            if (winner is null)
            {
                bool refused = pair.Extras.All(e => e.Row.State == "refused");
                // A quick end means something is wrong rather than nobody playing, so it is not repeated.
                again = pair.Idle && !refused && Environment.TickCount64 - began >= IdleRestartAfter.TotalMilliseconds;
                if (pair.Idle && !again) Backoff();
                Report(pair.Idle ? $"{(refused ? "Xbox refused the searches" : "The searches ended without a match")}{(again ? ". Starting them again." : IdleAuto ? $". Trying again in {IdleRetry.TotalSeconds:0} s." : ". Turn QUEUE off and on to try again.")}"
                    : $"{pair.MccQueue.Name} only: {(refused ? "Xbox refused the other searches" : "the other searches ended without a match")}.");
                return;
            }
            lock (_lock) pair.Winner = winner;
            string name = winner.Queue.Name;
            log($"{name} matched ({winner.Target}).");
            NoteFound(winner.Target, name, winner.Queue.Ranked ? "" : OneLine(DescribeModes(winner.Attributes))); // narrowed once the match is read
            var switched = WaitForSwitchAsync(pair, winner, stop); // this comes first; everything else can wait
            starting.Cancel();
            await starts;
            lock (_lock) MarkCancelled(pair.Extras.Where(e => e != winner));
            losers.AddRange(pair.Extras.Where(e => e != winner && e.Opened).Select(e => CleanUpAsync(pair, e)));
            if (!await switched)
            {
                NoteMatch(winner.Target, result: "Seat given back: MCC was not switched in time");
                if (pair.Idle) Backoff(); // the walk may fail the same way again, so not at once
                Report($"{name} seat given back: no {name} search started in time. " + (!pair.Idle ? "Search again to queue for everything."
                    : IdleAuto ? $"Searching without MCC again in {IdleRetry.TotalSeconds:0} s." : "Turn QUEUE off and on, or search in MCC, to queue for everything."));
                return;
            }
            await HandOffAsync(pair, winner, stop);
        }
        catch (OperationCanceledException) when (stop.IsCancellationRequested) { }
        catch (Exception ex)
        {
            log($"Error: {ex.GetBaseException().Message}");
            Report("The Toolbox's searches stopped after an error. See the log.");
        }
        finally
        {
            starting.Cancel();
            await starts; // a search still being submitted could otherwise appear after its cancel
            NoteMatch(pair.Winner?.Target, result: "Not joined", only: FoundResult);
            lock (_lock)
            {
                if (ReferenceEquals(_pair, pair)) _pair = null;
                foreach (var extra in pair.Extras)
                    if (extra.Row.State is "waiting" or "submitted" or "searching") extra.Row = extra.Row with { State = "ended" };
            }
            var rest = pair.Extras.Where(e => e.Opened && (losers.Count == 0 || e == pair.Winner)).Select(e => CleanUpAsync(pair, e));
            await Task.WhenAll([.. losers, .. rest]);
            // Only once the old searches are gone, so the two never overlap.
            if (again && !stop.IsCancellationRequested && StartIdle() is { } problem) Report($"Could not search again without MCC: {problem}");
        }
    }

    /// <summary>
    /// Submits every search: as many together as Xbox's limits leave room for, in the order of the list, and the rest as room
    /// comes back. Ends only when nothing is still being sent. Never throws.
    /// </summary>
    private async Task StartSearchesAsync(Pair pair, string create, string giveUp, string teach, CancellationToken stop)
    {
        var sending = new List<Task>();
        try
        {
            foreach (var extra in pair.Extras)
            {
                await TakeSearchTurnAsync(SearchTurn.Start, pair.Idle, stop);
                extra.Opened = true; // before sending: the reply may be what gets lost
                sending.Add(StartSearchAsync(pair, extra, create, giveUp, teach, stop));
            }
        }
        catch (OperationCanceledException) when (stop.IsCancellationRequested) { }
        catch (Exception ex) { log($"The searches could not all be started: {ex.GetBaseException().Message}"); }
        await Task.WhenAll(sending);
    }

    /// <summary>Submits one search, whose turn was already taken. Never throws.</summary>
    private async Task StartSearchAsync(Pair pair, Extra extra, string create, string giveUp, string teach, CancellationToken stop)
    {
        string name = extra.Queue.Name;
        try
        {
            for (int attempt = 0; ; attempt++)
            {
                if (attempt > 0) await TakeSearchTurnAsync(SearchTurn.StartAgain, pair.Idle, stop);
                var (code, body) = await SendSessionAsync(HttpMethod.Put, SessionUrl(pair.Scid, TicketTemplate, extra.Session), create, false, stop);
                if (code is 200 or 201)
                    (code, body) = await SendSearchAsync(HttpMethod.Post, HopperUrl(pair.Scid, extra.Queue.Hopper), new JsonObject
                    {
                        ["giveUpDuration"] = JsonNode.Parse(giveUp),
                        ["preserveSession"] = "never",
                        ["ticketSessionRef"] = new JsonObject { ["scid"] = pair.Scid, ["templateName"] = TicketTemplate, ["name"] = extra.Session },
                        ["ticketAttributes"] = extra.Attributes.DeepClone(),
                    }.ToJsonString(), stop, counted: true);
                if (code is 200 or 201)
                {
                    lock (_lock)
                    {
                        extra.Live = true;
                        extra.Row = extra.Row with { State = "submitted" };
                    }
                    if (!stop.IsCancellationRequested) Report($"Searching{(pair.Party.Length > 1 ? $" as a party of {pair.Party.Length}" : "")}.{teach}"); // the rows already name the queues
                    return;
                }
                // Over Xbox's limit: only waiting helps, and the turn that is taken next does the waiting.
                if (code == 429 && attempt < 2)
                {
                    HoldSearches(body, name);
                    continue;
                }
                log($"{name} search refused: HTTP {code} {Short(body)}");
                break;
            }
        }
        catch (OperationCanceledException) when (stop.IsCancellationRequested) { return; }
        catch (Exception ex) { log($"{name} search failed: {ex.GetBaseException().Message}"); }
        lock (_lock) extra.Row = extra.Row with { State = "refused" };
    }

    // A single search is read directly. With more, one list of the player's matches covers them all, and a new match in
    // it means one of them was just found. Each search is still read in turn, to notice when it ends.
    private async Task<Extra?> WaitForMatchAsync(Pair pair, string xuid, HashSet<string> known, Task starts, CancellationToken stop)
    {
        var looks = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int round = 0; ; round++)
        {
            await Task.Delay(NextPoll(), stop);
            await WaitForPollTurnAsync(stop);
            bool started = starts.IsCompleted; // read before the list, so a search accepted in between is not missed
            List<Extra> live;
            lock (_lock) live = [.. pair.Extras.Where(e => e.Live)];
            if (live.Count == 0)
            {
                if (started) return null;
                continue;
            }
            IReadOnlyList<Extra> check = live;
            if (pair.Extras.Count > 1)
            {
                check = round % 2 == 0 ? [live[round / 2 % live.Count]] : [];
                var (code, matches) = await ListMatchesAsync(pair.Scid, xuid, stop);
                if (code == 429) await Task.Delay(SlowPollInterval * 4, stop);
                // Xbox can list the seat a moment before it marks the search, so look a few times.
                foreach (string match in matches ?? [])
                    if (!known.Contains(match) && (looks[match] = looks.GetValueOrDefault(match) + 1) <= 4) check = live;
            }
            var results = await Task.WhenAll(check.Select(e => CheckAsync(pair, e, stop)));
            if (results.FirstOrDefault(e => e is not null) is { } found) return found;
        }
    }

    /// <summary>Returns the search if it has found a match.</summary>
    private async Task<Extra?> CheckAsync(Pair pair, Extra extra, CancellationToken stop)
    {
        var (code, status, target, document) = await ReadTicketAsync(pair.Scid, extra.Session, stop);
        if (code == 429) await Task.Delay(SlowPollInterval * 4, stop);
        if (code is not (200 or 204 or 404)) return null; // try again next time
        bool failedBefore;
        lock (_lock) failedBefore = target is not null && _failed.Contains(target);
        if (failedBefore)
        {
            log($"{extra.Queue.Name} was offered the match MCC could not connect to. That seat is given back.");
            lock (_lock)
            {
                extra.Target = target;
                extra.Live = false;
                extra.Row = extra.Row with { State = "ended" };
            }
            await StepAsync($"give back the {extra.Queue.Name} seat", () => LeaveAsync(pair.Scid, MatchTemplate, target!));
            return null;
        }
        lock (_lock)
        {
            bool wasSearching = extra.Row.State == "searching";
            if (code != 200) status = "ended";
            if (status.Length > 0) extra.Row = extra.Row with { State = status, ConfirmedAt = DateTimeOffset.Now };
            if (status == "found" && target is not null)
            {
                extra.Target = target;
                extra.Found = document;
                return extra;
            }
            if (status == "ended" || wasSearching && status != "searching") extra.Live = false; // expired or cancelled
        }
        return null;
    }

    private async Task HandOffAsync(Pair pair, Extra winner, CancellationToken stop)
    {
        string name = winner.Queue.Name;
        Report($"Giving MCC the held {name} match.");
        // The other players are already waiting and MCC takes about 3 s to read by itself, so tell it to at once.
        var nudge = NudgeAsync(pair, stop);
        bool handOver = await CancelMccSearchAsync(pair, pair.MccQueue.Name, stop);
        await nudge;
        if (!handOver)
        {
            StopMoving();
            return;
        }
        if (!await HappensAsync(pair.Delivered.Task, TapWait, stop)) await NudgeAsync(pair, stop);
        if (await HappensAsync(pair.Joined.Task, JoinWait, stop))
        {
            string match;
            lock (_lock) match = PossibleModes(pair, winner);
            Report($"MCC took the {name} seat and is connecting{(match.Length > 0 ? $": {OneLine(match)}" : "")}.");
            _ = WatchConnectionAsync(winner.Target!, name);
            return;
        }
        StopMoving();
        log(pair.Delivered.Task.IsCompleted ? "MCC read the match but did not join it." : "MCC never re-read its search.");
        Report($"MCC did not join the {name} match. Cancel the search in MCC and start again.");
    }

    // Any change to the session makes Xbox tell MCC to read it again.
    private async Task NudgeAsync(Pair pair, CancellationToken stop)
    {
        log("Nudging MCC to re-read its search.");
        string body = new JsonObject
        {
            ["members"] = new JsonObject { ["me"] = new JsonObject { ["properties"] = new JsonObject { ["custom"] = new JsonObject { ["toolboxNudge"] = Environment.TickCount64 } } } },
        }.ToJsonString();
        try { await SendSessionAsync(HttpMethod.Put, SessionUrl(pair.Scid, TicketTemplate, pair.MccSession), body, true, stop); }
        catch (Exception ex) when (ex is not OperationCanceledException) { log($"Nudge failed: {ex.GetBaseException().Message}"); }
    }

    /// <summary>Returns false when MCC's own search has to be kept, which also gives the Toolbox's seat back.</summary>
    private async Task<bool> CancelMccSearchAsync(Pair pair, string name, CancellationToken stop)
    {
        var (code, body) = await SendSearchAsync(HttpMethod.Delete, $"{HopperUrl(pair.Scid, pair.MccQueue.Hopper)}/tickets/{pair.MccTicket}", null, stop);
        bool cancelled = code is 200 or 202 or 204;
        var (_, status, mccTarget, _) = await ReadTicketAsync(pair.Scid, pair.MccSession, stop);
        bool delivered;
        lock (_lock)
        {
            delivered = pair.Delivered.Task.IsCompleted;
            if (!delivered && mccTarget is null && !cancelled) pair.HandingOff = false;
            else pair.Mcc = pair.Mcc with { State = "got the held match" };
        }
        if (mccTarget is not null)
        {
            // Both matched in the same instant. MCC was moved for the announced match, so it still gets that one.
            if (!delivered) log($"MCC's own {name} search also found a match ({mccTarget}). It is given back; MCC gets the announced one.");
            await StepAsync("give back MCC's own seat", () => LeaveAsync(pair.Scid, MatchTemplate, mccTarget));
        }
        else if (!delivered && !cancelled)
        {
            log($"{name} cancel returned HTTP {code} {Short(body)}; its search is '{status}'.");
            Report($"MCC's own {name} search could not be cancelled, so the held seat was given back.");
            return false;
        }
        return true;
    }

    private async Task CleanUpAsync(Pair pair, Extra extra)
    {
        string name = extra.Queue.Name;
        await StepAsync($"cancel the {name} search", async () =>
        {
            await TakeSearchTurnAsync(SearchTurn.Cancel, pair.Idle, default);
            return (await SendSearchAsync(HttpMethod.Delete, $"{HopperUrl(pair.Scid, extra.Queue.Hopper)}/tickets/{extra.Session}", null, default, counted: true)).Code;
        });
        lock (_lock) _searchesOwed = Math.Max(0, _searchesOwed - 1);
        // The search may have matched while it was being cancelled.
        try { extra.Target ??= (await ReadTicketAsync(pair.Scid, extra.Session, default)).Target; }
        catch (Exception ex) { log($"Could not re-check the {name} search: {ex.GetBaseException().Message}"); }
        await StepAsync($"leave the {name} search session", () => LeaveAsync(pair.Scid, TicketTemplate, extra.Session));
        if (extra.Target is { } target && !(extra == pair.Winner && pair.Joined.Task.IsCompleted))
            await StepAsync($"give back the {name} seat", () => LeaveAsync(pair.Scid, MatchTemplate, target));
    }

    private async Task StepAsync(string what, Func<Task<int>> step)
    {
        string problem = "";
        for (int attempt = 0; attempt < 4; attempt++)
        {
            // Over Xbox's limit, only waiting helps.
            if (attempt > 0) await Task.Delay(problem == "HTTP 429" ? SearchWindow / 3 : RetryInterval);
            try
            {
                int code = await step();
                if (code is 200 or 202 or 204 or 404) return;
                problem = $"HTTP {code}";
            }
            catch (Exception ex) { problem = ex.GetBaseException().Message; }
        }
        log($"Could not {what}: {problem}");
    }

    private void EndFor(string session)
    {
        lock (_lock)
        {
            if (_mccSearch is { } own && (Same(own.Session, session) || Same(own.Ticket, session))) _mccSearch = null;
            if (_return is { Walking: true } back && (Same(back.Session, session) || Same(back.Ticket, session)))
            {
                back.Stopped.TrySetResult(); // the walk back cancelled MCC's search
                return;
            }
            if (_pair is not { } pair || !Same(pair.MccSession, session) && !Same(pair.MccTicket, session)) return;
            if (pair.Delivered.Task.IsCompleted) return; // MCC always leaves its search once it has a match
            if (pair.Held) // the player is switching queue; the seat is given back if no new search follows in time
            {
                pair.Mcc = pair.Mcc with { State = "stopped" };
                pair.MccStopped.TrySetResult();
                return;
            }
        }
        End("MCC stopped searching");
    }

    private void End(string reason)
    {
        Pair? pair;
        lock (_lock)
        {
            pair = _pair;
            _pair = null;
            if (pair is not null)
            {
                pair.Mcc = pair.Mcc with { State = "stopped" };
                MarkCancelled(pair.Extras);
            }
        }
        if (pair is null) return;
        pair.Stop.Cancel();
        log($"Other searches ended: {reason}.");
        if (Enabled) Report(ReadyText());
    }

    private static void MarkCancelled(IEnumerable<Extra> extras)
    {
        foreach (var extra in extras)
            if (extra.Row.State != "refused") extra.Row = extra.Row with { State = "cancelled" };
    }

    // ── Xbox's request limits ────────────────────────────────────────────────

    private Task<(int Code, string Body)> SendSessionAsync(HttpMethod method, string url, string? body, bool ifMatch, CancellationToken token)
    {
        lock (_lock) Add(_sessionCalls);
        return send(method, url, "107", body, ifMatch, token);
    }

    /// <param name="counted">The request already took its turn with <see cref="TakeSearchTurnAsync"/>.</param>
    private Task<(int Code, string Body)> SendSearchAsync(HttpMethod method, string url, string? body, CancellationToken token, bool counted = false)
    {
        if (!counted) CountSearchCall();
        return send(method, url, "103", body, false, token);
    }

    /// <summary>A search request went to Xbox: the Toolbox's own, or one MCC sent itself. Both count against the same limit.</summary>
    private void CountSearchCall()
    {
        lock (_lock) Add(_searchCalls);
    }

    private static readonly TimeSpan Kept = TimeSpan.FromMinutes(6); // longer than any window that is counted

    private static void Add(Queue<long> calls)
    {
        long now = Environment.TickCount64;
        while (calls.TryPeek(out long at) && now - at > Kept.TotalMilliseconds) calls.Dequeue();
        calls.Enqueue(now);
    }

    // A little longer than Xbox's window: a request is counted here just before it is sent, and Xbox counts it when it arrives.
    private static int CountRecent(Queue<long> calls, TimeSpan window)
    {
        long now = Environment.TickCount64;
        double within = window.TotalMilliseconds * 16 / 15;
        return calls.Count(at => now - at <= within);
    }

    private TimeSpan NextPoll()
    {
        lock (_lock) return CountRecent(_sessionCalls, TimeSpan.FromMinutes(5)) < FastPollBudget ? PollInterval : SlowPollInterval;
    }

    // Reading the searches is the only session traffic that can wait, so it is what keeps the Toolbox under Xbox's session limits.
    private async Task WaitForPollTurnAsync(CancellationToken stop)
    {
        while (true)
        {
            lock (_lock)
                if (_closing || CountRecent(_sessionCalls, SearchWindow) < PollBurst && CountRecent(_sessionCalls, SustainWindow) < PollSustain) return;
            await Task.Delay(SearchWindow / 60, stop);
        }
    }

    private enum SearchTurn { Start, StartAgain, Cancel }

    private int _searchesOwed;      // searches submitted whose cancel has not been sent yet: each still costs one request
    private long _searchesHeldUntil; // Xbox answered 429: nothing that can wait is sent before this
    private bool _saidLongLimit;

    /// <summary>
    /// Waits until one more search request fits under Xbox's limits, and counts it. Every search the Toolbox starts is cancelled
    /// later, so a start is only let through when its cancel fits in the 5 minutes as well. MCC's own requests are never held up:
    /// they go straight to Xbox, which is why room is always left for them.
    /// </summary>
    /// <param name="idle">MCC waits at its menu, so it has no search of its own to cancel: one request fewer is kept free.</param>
    private async Task TakeSearchTurnAsync(SearchTurn turn, bool idle, CancellationToken stop)
    {
        int burstLimit = SearchBurst - MccSearchRoom - (idle ? 0 : 1);
        while (true)
        {
            bool sayLong = false;
            lock (_lock)
            {
                int burst = CountRecent(_searchCalls, SearchWindow), sustain = CountRecent(_searchCalls, SustainWindow);
                bool longRoom = turn == SearchTurn.Cancel ? sustain < SearchSustain - MccCancelRoomLong
                    : sustain + _searchesOwed + (turn == SearchTurn.Start ? 2 : 1) <= SearchSustain - MccSearchRoomLong;
                if (_closing || Environment.TickCount64 >= _searchesHeldUntil && burst < burstLimit && longRoom)
                {
                    Add(_searchCalls);
                    if (turn == SearchTurn.Start) _searchesOwed++;
                    if (longRoom) _saidLongLimit = false;
                    return;
                }
                if (!longRoom && turn != SearchTurn.Cancel && !_saidLongLimit) sayLong = _saidLongLimit = true;
            }
            if (sayLong) log($"Xbox allows {SearchSustain} search requests in 5 minutes, and that is nearly used up. The remaining searches start as soon as there is room.");
            await Task.Delay(SearchWindow / 60, stop);
        }
    }

    /// <summary>Xbox turned a search request away for coming too fast. Its answer says which limit it was.</summary>
    private void HoldSearches(string body, string queue)
    {
        bool longLimit = TryParse(body)?["periodInSeconds"]?.ToString() == "300";
        var wait = longLimit ? SearchWindow * 4 : SearchWindow;
        lock (_lock) _searchesHeldUntil = Math.Max(_searchesHeldUntil, Environment.TickCount64 + (long)wait.TotalMilliseconds);
        log($"Xbox turned the {queue} search away: too many search requests in {(longLimit ? "5 minutes" : "15 seconds")}. Trying again in {wait.TotalSeconds:0.#} s.");
    }

    // ── Helpers ──────────────────────────────────────────────────────────────

    // "Halo3_brSlayer" -> "Halo 3: BR Slayer"
    internal static string DescribeModes(JsonObject attributes) => ModesOf(attributes).Contains("any") ? "Whole playlist" : string.Join("\n", ModesOf(attributes).Select(m => m.Split('_', 2)).GroupBy(p => p[0])
        .Select(game => $"{GameName(game.Key)}: {string.Join(", ", game.Select(p => p.Length < 2 ? "any" : ModeName(p[1])))}"));

    private void Report(string status)
    {
        Status = status;
        log(status);
        StatusChanged?.Invoke(status);
    }

    private async Task<(int Code, string Status, string? Target, JsonObject? Document)> ReadTicketAsync(string scid, string session, CancellationToken token)
    {
        var (code, body) = await SendSessionAsync(HttpMethod.Get, SessionUrl(scid, TicketTemplate, session), null, false, token);
        var document = code == 200 ? TryParse(body) : null;
        var system = document?["servers"]?["matchmaking"]?["properties"]?["system"];
        return (code, (string?)system?["status"] ?? "", (string?)system?["targetSessionRef"]?["name"], document);
    }

    private static string QueueLabel(JsonObject ticketSession) =>
        (string?)ticketSession["servers"]?["matchmaking"]?["properties"]?["custom"]?["ticketHopperName"] ?? "none";

    /// <summary>The join MCC is working on now, so its game traffic can be logged beside it.</summary>
    public (string Kind, double Seconds, string Name)? Connecting
    {
        get
        {
            lock (_lock)
                foreach (var (name, join) in _joins)
                    if (!_left.Contains(name) && Environment.TickCount64 - join.At is var age && age <= ConnectWindow.TotalMilliseconds)
                        return (join.Kind, age / 1000.0, name);
            return null;
        }
    }

    private async Task<int> LeaveAsync(string scid, string template, string session) => (await SendSessionAsync(
        HttpMethod.Put, SessionUrl(scid, template, session), "{\"members\":{\"me\":null}}", true, default)).Code;

    private static async Task<bool> HappensAsync(Task task, TimeSpan limit, CancellationToken stop)
    {
        try { await task.WaitAsync(limit, stop); return true; }
        catch (TimeoutException) { return false; }
    }

    private static string Listed(IReadOnlyList<string> names) =>
        names.Count < 2 ? string.Concat(names) : $"{string.Join(", ", names.SkipLast(1))} and {names[^1]}";

    private const string ReadyStart = "Ready.";
    /// <summary>Nothing is going on and nothing is asked of the player: the status only says Multi Queue is ready.</summary>
    public bool OnlyReady => Status.StartsWith(ReadyStart, StringComparison.Ordinal);

    private string ReadyText()
    {
        var selected = Selected;
        var ticked = All.Where(q => selected.Contains(q.Key)).ToList();
        var missing = ticked.Where(q => LearnedModes(q, 1) is null).Select(q => q.Name).ToList();
        return NotLeader ? "Waiting: you are not the party leader. Only the leader's Toolbox can search several queues and switch. This continues when you lead or play alone."
            : ticked.Count == 0 ? "Tick the queues you want."
            : missing.Count > 0 && !SearchedBefore ? "Search any queue once in MCC (start, then cancel). The Toolbox keeps what it needs from that, so it is only needed once."
            : missing.Count > 0 ? $"Search {Listed(missing)} once in MCC (start, then cancel) so the Toolbox can learn {(missing.Count > 1 ? "them" : "it")}."
            : $"{ReadyStart} Search one of these in MCC and the Toolbox runs the rest, or turn on QUEUE: {Listed([.. ticked.Select(q => q.Name)])}.";
    }

    /// <summary>
    /// The modes MCC last searched in this queue, or every mode on offer when its settings are built instead. Null when the Toolbox
    /// cannot search the queue until MCC has searched it once.
    /// </summary>
    public string[]? LearnedModes(SocialQueue queue, int party) =>
        (LoadLearned(queue, party) ?? BuiltSettings(queue, party, KnownBuild())) is { } learned ? [.. ModesOf(learned)] : null;

    private static string LearnedKey(SocialQueue queue, int party) => party > 1 ? $"{queue.Key}-party{party}" : queue.Key;

    // A party without settings of its own uses the solo ones, where only the group skill differs. That includes a party that fills
    // a whole team: MCC sent IsFullTeam 0 for four players in 4v4 and for one in 1v1, the same as for everyone else.
    // Ranked settings carry the rank of exactly these players. They are never reused for another party, and expire because
    // ranks change and the playlists rotate weekly.
    private JsonObject? LoadLearned(SocialQueue queue, int party = 1) =>
        queue.Ranked ? DateTime.UtcNow - File.GetLastWriteTimeUtc(learnedFile(LearnedKey(queue, party))) < TimeSpan.FromDays(7) ? ReadLearned(LearnedKey(queue, party)) : null
        : ReadLearned(LearnedKey(queue, party)) ?? (party > 1 ? ReadLearned(queue.Key) : null);

    private const string LearnedParty = "ToolboxParty"; // only in the saved file, never sent

    private static string PartyMark(string[] party) => Convert.ToHexString(
        System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(string.Join(",", party))))[..16];

    private JsonObject? ReadLearned(string key)
    {
        string file = learnedFile(key);
        try { return File.Exists(file) ? TryParse(File.ReadAllText(file)) : null; }
        catch (IOException) { return null; }
    }

    // GameMode ends with the MCC build, e.g. "...-1_3528_0_0"; a search from another build would never match.
    private static string BuildOf(JsonObject attributes) => ((string?)attributes["GameMode"] ?? "").Split('-')[^1];

    private static JsonObject? TryParse(string text)
    {
        try { return JsonNode.Parse(text) as JsonObject; }
        catch (JsonException) { return null; }
    }

    private static bool TryParseSession(Uri uri, out string template, out string name)
    {
        template = name = "";
        var parts = uri.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries);
        if (!Same(uri.Host, "sessiondirectory.xboxlive.com") ||
            parts.Length != 6 || !Same(parts[2], "sessionTemplates") || !Same(parts[4], "sessions")) return false;
        template = parts[3];
        name = parts[5];
        return true;
    }

    private static bool Same(string? a, string? b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
    private static string Short(string text) => text.Length > 300 ? text[..300] : text;
    private static string SessionUrl(string scid, string template, string name) =>
        $"https://sessiondirectory.xboxlive.com/serviceconfigs/{scid}/sessionTemplates/{template}/sessions/{name}";
    private static string HopperUrl(string scid, string hopper) =>
        $"https://smartmatch.xboxlive.com/serviceconfigs/{scid}/hoppers/{hopper}";
}
