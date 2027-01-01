using System.IO;
using System.Net.Http;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace HaloToolbox;

/// <summary>
/// Which modes each social queue offers in a given week, from the two files MCC itself downloads at start: its schedule
/// (config/hopper-collections.json: one named collection per week, which adds that week's featured mode to a base list) and its
/// playlist database (config/FindGameHopperDB-v4.xml: every playlist's maps by mode). The copy of the database in MCC's install
/// folder is older and names the wrong featured mode, so it is not used.
/// Has no dependency on the app, so tests/DualQueueChecks can read made-up files.
/// </summary>
internal sealed class PlaylistSchedule
{
    /// <param name="Until">When this stops being right: the week's end, or the start of a week that begins before that.</param>
    /// <param name="ByHopper">Modes like "Halo3_fiestaFeatured" by the playlist's Xbox queue name, as MCC's database spells it.</param>
    internal sealed record Week(string Collection, DateTime Until, IReadOnlyDictionary<string, string[]> ByHopper)
    {
        /// <summary>Empty when the database has no social playlist for this queue this week.</summary>
        public string[] For(string hopper)
        {
            // Rocket Race has its own playlist whose queue name differs from 4v4's only in one letter's case, so the exact name goes first.
            if (ByHopper.TryGetValue(hopper, out var exact)) return exact;
            var alike = ByHopper.Where(p => string.Equals(p.Key, hopper, StringComparison.OrdinalIgnoreCase)).ToArray();
            return alike.Length == 1 ? alike[0].Value : [];
        }
    }

    private sealed record Collection(string? Inherits, JsonObject? Base, JsonObject? Additions, JsonObject? Subtractions);
    private sealed record Playlist(string Id, string Hopper, (string Tag, string[] Games)[] Modes);

    private const string Tags = "AvailableMixTags", Hoppers = "AvailableHoppers";
    // A map's name starts with its game, as in "_map_id_haloreach_countdown". Halo 2 Anniversary's maps are called groundhog.
    private static readonly Dictionary<string, string> GameOfMap = new()
    {
        ["haloreach"] = "HaloReach", ["halo1"] = "Halo1", ["halo2"] = "Halo2", ["groundhog"] = "Halo2A",
        ["halo3"] = "Halo3", ["halo3odst"] = "Halo3ODST", ["halo4"] = "Halo4",
    };

    private readonly (DateTime Start, DateTime End, string Collection)[] _weeks;
    private readonly Dictionary<string, Collection> _collections;
    private readonly string _fallback;
    private readonly Playlist[] _playlists;

    private PlaylistSchedule((DateTime, DateTime, string)[] weeks, Dictionary<string, Collection> collections, string fallback, Playlist[] playlists) =>
        (_weeks, _collections, _fallback, _playlists) = (weeks, collections, fallback, playlists);

    /// <summary>Throws when either file is not what MCC downloads.</summary>
    public static PlaylistSchedule Parse(string scheduleJson, string databaseXml)
    {
        var root = JsonNode.Parse(scheduleJson)!.AsObject();
        var collections = root["HopperCollectionDefinitions"]!.AsObject().ToDictionary(c => c.Key, c => new Collection(
            (string?)c.Value!["Inherits"], c.Value["Base"] as JsonObject, c.Value["Additions"] as JsonObject, c.Value["Subtractions"] as JsonObject));
        var weeks = root["HopperSchedule"]!.AsArray().Select(w => (Time(w!["StartDateUtc"]), Time(w["EndDateUtc"]), (string)w["HopperCollection"]!)).ToArray();

        var playlists = XDocument.Parse(databaseXml.TrimStart('\uFEFF')).Descendants("Playlist")
            .Where(p => (string?)p.Attribute("isMix") == "true" && p.Attribute("mpsdHopperName") is not null)
            .Select(p =>
            {
                string[] listed = Split((string?)p.Attribute("availableMixTags"));
                var modes = p.Elements("HopperEntry").Select(e => (Tag: (string?)e.Attribute("tag") ?? "", Game: Game((string?)e.Attribute("map"))))
                    .Where(e => e.Game is not null && listed.Contains(e.Tag))
                    .GroupBy(e => e.Tag).Select(g => (g.Key, g.Select(e => e.Game!).Distinct().ToArray())).ToArray();
                return new Playlist((string)p.Attribute("id")!, (string)p.Attribute("mpsdHopperName")!, modes);
            }).ToArray();
        if (collections.Count == 0 || playlists.Length == 0) throw new FormatException("No collections or no playlists in MCC's files.");
        return new(weeks, collections, (string?)root["FallbackCollectionName"] ?? "", playlists);
    }

    private static DateTime Time(JsonNode? text) =>
        DateTime.Parse((string)text!, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.AdjustToUniversal | System.Globalization.DateTimeStyles.AssumeUniversal);

    private static string[] Split(string? list) => (list ?? "").Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);

    private static string? Game(string? map) =>
        Regex.Match(map ?? "", "^_map_id_([a-z0-9]+)_") is { Success: true } named && GameOfMap.TryGetValue(named.Groups[1].Value, out string? game) ? game : null;

    public Week At(DateTime utc)
    {
        // Weeks follow each other without overlap, except for a few long entries from 2024. Where two cover the same moment the
        // one that started last is taken, which is a guess: no such moment lies in the future.
        var now = _weeks.Where(w => w.Start <= utc && utc < w.End.AddSeconds(1)).OrderByDescending(w => w.Start).FirstOrDefault(); // ends are written as 16:59:59
        string name = now.Collection ?? _fallback;
        var until = _weeks.Where(w => w.Start > utc).Select(w => w.Start).Append(now.Collection is null ? DateTime.MaxValue : now.End.AddSeconds(1)).Min();

        HashSet<string> tags = [.. Resolve(name, Tags)], hoppers = [.. Resolve(name, Hoppers)];
        var byHopper = new Dictionary<string, string[]>();
        foreach (var playlist in _playlists.Where(p => hoppers.Contains(p.Id)))
            byHopper[playlist.Hopper] = [.. byHopper.GetValueOrDefault(playlist.Hopper, []).Union(
                playlist.Modes.Where(m => tags.Contains(m.Tag)).SelectMany(m => m.Games.Select(game => $"{game}_{m.Tag}")))];
        return new(name, until, byHopper);
    }

    // What a collection lists: its parent's list, replaced by its own Base if it has one, plus Additions, minus Subtractions.
    private List<string> Resolve(string name, string list, int depth = 0)
    {
        if (depth > 16 || !_collections.TryGetValue(name, out var collection)) return [];
        var all = collection.Inherits is { } parent ? Resolve(parent, list, depth + 1) : [];
        if (Names(collection.Base, list) is { } own) all = own;
        all.AddRange(Names(collection.Additions, list) ?? []);
        if (Names(collection.Subtractions, list) is { } gone) all.RemoveAll(gone.Contains);
        return all;
    }

    private static List<string>? Names(JsonObject? part, string list) =>
        part?[list] is JsonArray names ? [.. names.Select(n => (string?)n ?? "").Where(n => n.Length > 0)] : null;
}

/// <summary>
/// Keeps PlaylistSchedule current: reads the copies saved last time, then downloads both files from Halo Waypoint, where MCC gets
/// them. They are public and need no sign-in. The schedule lists the weeks until August 2027, so a saved copy stays right for
/// months without a connection; it is still fetched again a few times a day in case 343 changes a week.
/// </summary>
internal sealed class PlaylistScheduleFeed(string scheduleFile, string databaseFile, Action<string> log)
{
    private const string Address = "https://gamecms-hacs.svc.halowaypoint.com/hmcc/none/file/config/";
    private static readonly TimeSpan Again = TimeSpan.FromHours(6), AfterFailure = TimeSpan.FromMinutes(10);
    // Not through the Toolbox's own proxy, which would open and re-sign this like one of MCC's requests.
    private static readonly HttpClient Http = new(new HttpClientHandler { UseProxy = false }) { Timeout = TimeSpan.FromSeconds(30) };

    private PlaylistSchedule? _schedule;
    private PlaylistSchedule.Week? _week;
    private string _reported = "";

    /// <summary>The modes this queue offers now, or null while no schedule could be read.</summary>
    public IReadOnlyCollection<string>? OfferedNow(string hopper)
    {
        var (schedule, week) = (_schedule, _week);
        if (schedule is null) return null;
        if (week is null || DateTime.UtcNow >= week.Until) _week = week = Report(schedule.At(DateTime.UtcNow)); // the weekly change
        return week.For(hopper);
    }

    public void Start() => Task.Run(async () =>
    {
        try { Use(File.ReadAllText(scheduleFile), File.ReadAllText(databaseFile)); }
        catch (Exception) { } // nothing saved yet, or not readable: the download below replaces it
        while (true)
        {
            bool read = false;
            try
            {
                string schedule = await Http.GetStringAsync(Address + "hopper-collections.json"), database = await Http.GetStringAsync(Address + "FindGameHopperDB-v4.xml");
                Use(schedule, database);
                read = true;
                File.WriteAllText(scheduleFile, schedule);
                File.WriteAllText(databaseFile, database);
            }
            catch (Exception problem)
            {
                log($"MCC's playlist schedule was not {(read ? "saved" : "read")} ({problem.Message}). {(_schedule is null ? "Featured modes show once MCC has searched them." : "Using the copy read before.")}");
            }
            await Task.Delay(read ? Again : AfterFailure);
        }
    });

    private void Use(string schedule, string database)
    {
        var parsed = PlaylistSchedule.Parse(schedule, database);
        (_week, _schedule) = (Report(parsed.At(DateTime.UtcNow)), parsed);
    }

    private PlaylistSchedule.Week Report(PlaylistSchedule.Week week)
    {
        string featured = string.Join(", ", week.ByHopper.Values.SelectMany(m => m).Select(m => m.Split('_', 2)[^1])
            .Where(m => m.EndsWith("Featured", StringComparison.Ordinal)).Distinct().Order());
        string line = $"MCC's playlist schedule: this week's featured modes are {(featured.Length == 0 ? "none" : featured)} (collection {week.Collection}, until {week.Until:u}).";
        if (line != _reported) log(_reported = line);
        return week;
    }
}
