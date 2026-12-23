using System.IO;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace HaloToolbox;

public enum RankCheckOutcome
{
    /// <summary>No altered spelling returned a usable rank. Other spellings may still exist.</summary>
    NothingFound,
    /// <summary>An altered spelling returned a record with the official rank.</summary>
    SameRank,
    /// <summary>An altered spelling returned a rank that differs from the official one.</summary>
    DifferentRank,
    /// <summary>At least one request failed and the rest found no difference.</summary>
    Incomplete
}

/// <summary>One stat record exactly as Waypoint returned it. Fields holds every value except its name.</summary>
public sealed record AlteredRank(string StatName, int Rank, string Fields = "");

/// <summary>One line of the side-by-side view of a playlist's official and altered records.</summary>
public sealed record RankCopy(string Kind, string StatName, string RankText, string Fields);

public sealed record PlaylistRank
{
    public string Playlist { get; init; } = "";
    public string StatName { get; init; } = "";
    /// <summary>Null when Waypoint returned no rank. Never shown as rank 1.</summary>
    public int? Rank { get; init; }
    public RankCheckOutcome Outcome { get; init; }
    public IReadOnlyList<AlteredRank> AlteredRanks { get; init; } = [];
    public string OfficialFields { get; init; } = "";
    public int SpellingsChecked { get; init; }
    public int SpellingsFailed { get; init; }

    public bool HasCopies => AlteredRanks.Count > 0;
    public IReadOnlyList<RankCopy> Copies =>
    [
        new("OFFICIAL", StatName, RankText, OfficialFields.Length > 0 ? OfficialFields : "Nothing returned"),
        .. AlteredRanks.Select(x => new RankCopy("ALTERED", x.StatName, x.Rank.ToString(), x.Fields))
    ];
    public string CopiesSummary =>
        $"{AlteredRanks.Count} altered record(s) found in {SpellingsChecked} spellings checked" +
        (SpellingsFailed > 0 ? $"; {SpellingsFailed} could not be checked." : ".") +
        " Other spellings may exist.";

    public bool IsMismatch => Outcome == RankCheckOutcome.DifferentRank;
    public string RankText => Rank?.ToString() ?? "No rank";
    public string AlteredText => AlteredRanks.Count == 0
        ? "—"
        : string.Join(", ", AlteredRanks.Select(x => $"{x.Rank} ({x.StatName})"));
    public string OutcomeText => Outcome switch
    {
        RankCheckOutcome.DifferentRank => "POSSIBLE LEVEL LOCK",
        RankCheckOutcome.SameRank => "Altered copy, same rank",
        RankCheckOutcome.Incomplete => "Check incomplete",
        _ => "No altered copy found"
    };
}

public sealed class PlayerProfile
{
    public string Target { get; init; } = "";
    public string Xuid { get; init; } = "";
    public string ClanTag { get; init; } = "";
    public long Xp { get; init; }
    public int? OverallSkillRank { get; init; }
    public long TimePlayedSeconds { get; init; }
    public long Games { get; init; }
    public long Wins { get; init; }
    public long Losses { get; init; }
    public long Kills { get; init; }
    public long Deaths { get; init; }
    public long Assists { get; init; }
    public bool RanksLoaded { get; init; }
    public DateTimeOffset FetchedAt { get; init; }
    public IReadOnlyList<PlaylistRank> Ranks { get; init; } = [];

    public double KillDeathRatio => Deaths > 0 ? (double)Kills / Deaths : Kills;
    public double WinRate => Games > 0 ? 100.0 * Wins / Games : 0;

    public string ToReport()
    {
        var text = new StringBuilder();
        text.AppendLine($"MCC profile: {Target}");
        text.AppendLine($"XUID: {Xuid}");
        text.AppendLine($"Checked: {FetchedAt.ToUniversalTime():yyyy-MM-dd HH:mm:ss} UTC");
        text.AppendLine($"Overall skill rank: {OverallSkillRank?.ToString() ?? "not returned"}");
        text.AppendLine($"Record: {Wins:N0}W / {Losses:N0}L, {Kills:N0}K / {Deaths:N0}D ({KillDeathRatio:F2} K/D)");
        text.AppendLine();
        if (!RanksLoaded)
            text.AppendLine("Playlist ranks could not be loaded.");
        text.AppendLine();
        foreach (var rank in Ranks)
        {
            text.AppendLine($"{rank.Playlist} [{rank.StatName}]: {rank.RankText} - {rank.OutcomeText}");
            if (rank.AlteredRanks.Count > 0)
            {
                foreach (var copy in rank.Copies)
                    text.AppendLine($"    {copy.Kind} {copy.StatName}: {copy.RankText} ({copy.Fields})");
                text.AppendLine($"    {rank.CopiesSummary}");
            }
        }
        return text.ToString();
    }
}

public sealed class PlayerProfileUnauthorizedException(string? message = null)
    : Exception(message ?? "MCC rejected the stored authorization.");

/// <summary>Read-only Halo Waypoint lookup for one player's service record and playlist ranks.</summary>
public sealed class PlayerProfileService(HttpClient http)
{
    private const string BaseUrl = "https://mccapi.svc.halowaypoint.com/hmcc";

    private static readonly Dictionary<string, string> PlaylistLabels = new(StringComparer.OrdinalIgnoreCase)
    {
        ["H3RankedSlayer"] = "Halo 3 Team Slayer",
        ["H3Hardcore"] = "Halo 3 Hardcore",
        ["H3TeamDoubles"] = "Halo 3 Team Doubles",
        ["H3HardcoreDoubles"] = "Halo 3 Hardcore Doubles",
        ["HCEDoubles"] = "Halo CE Doubles",
        ["H4_SQUAD_BATTLE"] = "Halo 4 Squad Battle",
        ["WENATCHEE_INV"] = "Reach Invasion",
        ["WENATCHEE_HC"] = "Reach Hardcore",
        ["H2CHardcore"] = "Halo 2 Classic Hardcore",
        ["H2AHardcore"] = "Halo 2 Anniversary Hardcore"
    };

    // A name no playlist uses: its reply shows what Waypoint sends for a stat that does not exist.
    private const string MissingStatName = "toolboxNoSuchStat0";
    private const int MaxParallelRequests = 4;

    private sealed record Playlist(string Label, string StatName);
    private sealed record RankRecord(int? Rank, string Fields);

    public async Task<PlayerProfile> FetchAsync(
        string target, string token, CancellationToken cancellationToken = default)
    {
        target = target.Trim();
        if (target.Length is 0 or > 32)
            throw new ArgumentException("Enter one gamertag or XUID, up to 32 characters.");

        string who = Regex.IsMatch(target, @"^\d{12,20}$")
            ? $"xuid({target})"
            : $"gt({Uri.EscapeDataString(target)})";
        using var record = await GetAsync($"{BaseUrl}/users/{who}/service-record", token, cancellationToken);
        var root = record.RootElement;
        string xuid = ReadText(root, "xuid");
        if (!Regex.IsMatch(xuid, @"^\d{12,20}$"))
            throw new InvalidDataException("Waypoint returned a service record without a valid XUID.");

        var multiplayer = root.TryGetProperty("multiplayer", out var mp) ? mp : default;
        IReadOnlyList<PlaylistRank> ranks = [];
        bool ranksLoaded = false;
        try
        {
            ranks = await FetchRanksAsync(xuid, token, cancellationToken);
            ranksLoaded = true;
        }
        catch (Exception ex) when (IsRequestFailure(ex, cancellationToken)) { }

        return new PlayerProfile
        {
            Target = target,
            Xuid = xuid,
            ClanTag = ReadText(root, "clanTag"),
            Xp = ReadLong(root, "xp") ?? 0,
            OverallSkillRank = ReadRank(root),
            TimePlayedSeconds = ReadLong(root, "timePlayedSeconds") ?? 0,
            Games = ReadLong(multiplayer, "gamesPlayed") ?? 0,
            Wins = ReadLong(multiplayer, "wins") ?? 0,
            Losses = ReadLong(multiplayer, "losses") ?? 0,
            Kills = ReadLong(multiplayer, "kills") ?? 0,
            Deaths = ReadLong(multiplayer, "deaths") ?? 0,
            Assists = ReadLong(multiplayer, "assists") ?? 0,
            FetchedAt = DateTimeOffset.UtcNow,
            RanksLoaded = ranksLoaded,
            Ranks = ranks
        };
    }

    private async Task<IReadOnlyList<PlaylistRank>> FetchRanksAsync(string xuid, string token, CancellationToken cancellationToken)
    {
        using var playlistJson = await GetAsync($"{BaseUrl}/playlists", token, cancellationToken);
        var playlists = ParsePlaylists(playlistJson.RootElement);
        if (playlists.Count == 0)
            throw new InvalidDataException("Waypoint returned no ranked playlists.");

        var official = await FetchRankBatchAsync(xuid, playlists.Select(x => x.StatName), token, cancellationToken);
        bool missingLooksLikeRankOne = await MissingStatReturnsRankOneAsync(xuid, token, cancellationToken);
        var variants = playlists.ToDictionary(x => x.StatName, x => AlteredSpellings(x.StatName), StringComparer.Ordinal);

        // One spelling of each playlist per request: names that differ only by case must not share a request.
        using var slots = new SemaphoreSlim(MaxParallelRequests);
        var rounds = await Task.WhenAll(Enumerable.Range(0, variants.Values.Max(x => x.Count)).Select(async round =>
        {
            var batch = playlists.Where(x => round < variants[x.StatName].Count)
                .Select(x => (x.StatName, Spelling: variants[x.StatName][round]))
                .ToList();
            await slots.WaitAsync(cancellationToken);
            try
            {
                return (Batch: batch, Found: await FetchRankBatchAsync(xuid, batch.Select(x => x.Spelling), token, cancellationToken));
            }
            catch (Exception ex) when (IsRequestFailure(ex, cancellationToken))
            {
                return (Batch: batch, Found: (Dictionary<string, RankRecord>?)null);
            }
            finally
            {
                slots.Release();
            }
        }));

        return playlists.Select(playlist =>
        {
            var record = official.GetValueOrDefault(playlist.StatName);
            var altered = new List<AlteredRank>();
            int failed = 0;
            foreach (var (batch, found) in rounds)
            {
                string? spelling = batch.FirstOrDefault(x => x.StatName == playlist.StatName).Spelling;
                if (spelling is null)
                    continue;
                if (found is null)
                    failed++;
                else if (found.GetValueOrDefault(spelling) is { Rank: { } rank } copy &&
                         (rank > 1 || !missingLooksLikeRankOne))
                    altered.Add(new AlteredRank(spelling, rank, copy.Fields));
            }
            return new PlaylistRank
            {
                Playlist = playlist.Label,
                StatName = playlist.StatName,
                Rank = record?.Rank,
                OfficialFields = record?.Fields ?? "",
                AlteredRanks = altered,
                SpellingsChecked = variants[playlist.StatName].Count - failed,
                SpellingsFailed = failed,
                Outcome = Classify(record?.Rank, altered, failed > 0)
            };
        }).OrderByDescending(x => x.IsMismatch).ThenByDescending(x => x.Rank ?? 0).ToList();
    }

    /// <summary>True when rank 1 cannot be told apart from a missing stat, including when the test request fails.</summary>
    private async Task<bool> MissingStatReturnsRankOneAsync(string xuid, string token, CancellationToken cancellationToken)
    {
        try
        {
            var reply = await FetchRankBatchAsync(xuid, [MissingStatName], token, cancellationToken);
            return reply.GetValueOrDefault(MissingStatName)?.Rank is not null;
        }
        catch (Exception ex) when (IsRequestFailure(ex, cancellationToken))
        {
            return true;
        }
    }

    private static RankCheckOutcome Classify(int? official, IReadOnlyList<AlteredRank> altered, bool incomplete) =>
        altered.Any(x => x.Rank != official) ? RankCheckOutcome.DifferentRank
        : incomplete ? RankCheckOutcome.Incomplete
        : altered.Count > 0 ? RankCheckOutcome.SameRank
        : RankCheckOutcome.NothingFound;

    /// <summary>All-lowercase, all-uppercase, every letter flipped on its own, then each mix of lowered capitals.</summary>
    internal static IReadOnlyList<string> AlteredSpellings(string statName)
    {
        var spellings = new List<string> { statName.ToLowerInvariant(), statName.ToUpperInvariant() };
        for (int i = 0; i < statName.Length; i++)
        {
            char flipped = char.IsUpper(statName[i]) ? char.ToLowerInvariant(statName[i]) : char.ToUpperInvariant(statName[i]);
            spellings.Add(statName[..i] + flipped + statName[(i + 1)..]);
        }

        var capitals = Enumerable.Range(0, statName.Length).Where(i => char.IsUpper(statName[i])).Take(5).ToList();
        for (int mask = 1; mask < 1 << capitals.Count; mask++)
        {
            char[] mixed = statName.ToCharArray();
            for (int bit = 0; bit < capitals.Count; bit++)
                if ((mask & (1 << bit)) != 0)
                    mixed[capitals[bit]] = char.ToLowerInvariant(mixed[capitals[bit]]);
            spellings.Add(new string(mixed));
        }
        return spellings.Where(x => x != statName).Distinct(StringComparer.Ordinal).ToList();
    }

    private static List<Playlist> ParsePlaylists(JsonElement root)
    {
        var playlists = new List<Playlist>();
        if (!root.TryGetProperty("ranked", out var ranked) || ranked.ValueKind != JsonValueKind.Array)
            return playlists;
        foreach (var item in ranked.EnumerateArray())
        {
            string id = ReadText(item, "id"), statName = ReadText(item, "hopperStatName"), name = ReadText(item, "name");
            if (!Regex.IsMatch(statName, "^[A-Za-z0-9_]{1,64}$") ||
                playlists.Any(x => x.StatName.Equals(statName, StringComparison.OrdinalIgnoreCase)))
                continue;
            playlists.Add(new Playlist(PlaylistLabels.GetValueOrDefault(id) ?? (name.Length > 0 ? name : id), statName));
        }
        return playlists;
    }

    /// <summary>Matches replies to requested names without regard to case, because Waypoint may echo its own spelling.</summary>
    private async Task<Dictionary<string, RankRecord>> FetchRankBatchAsync(
        string xuid, IEnumerable<string> statNames, string token, CancellationToken cancellationToken)
    {
        using var json = await GetAsync(
            $"{BaseUrl}/users/xuid({xuid})/skill-ranks?hoppers={string.Join(",", statNames)}", token, cancellationToken);
        if (!json.RootElement.TryGetProperty("skillRanks", out var items) || items.ValueKind != JsonValueKind.Array)
            throw new InvalidDataException("Waypoint returned no skill rank list.");
        var ranks = new Dictionary<string, RankRecord>(StringComparer.OrdinalIgnoreCase);
        foreach (var item in items.EnumerateArray())
            if (ReadText(item, "hopperName") is { Length: > 0 } name)
                ranks[name] = new RankRecord(ReadRank(item), string.Join(" · ", item.EnumerateObject()
                    .Where(x => x.Name != "hopperName")
                    .Select(x => $"{x.Name}: {x.Value}")));
        return ranks;
    }

    private async Task<JsonDocument> GetAsync(string url, string token, CancellationToken cancellationToken)
    {
        using var request = new HttpRequestMessage(HttpMethod.Get, url);
        request.Headers.TryAddWithoutValidation("X-343-Authorization-Spartan", token);
        request.Headers.TryAddWithoutValidation("Accept", "application/json");
        request.Headers.TryAddWithoutValidation("User-Agent", "cpprestsdk/2.9.0");
        using var response = await http.SendAsync(request, cancellationToken);
        if (response.StatusCode == HttpStatusCode.Unauthorized)
            throw new PlayerProfileUnauthorizedException();
        if (response.StatusCode == HttpStatusCode.NotFound)
            throw new KeyNotFoundException("Waypoint has no MCC service record for that player. Check the spelling.");
        if (!response.IsSuccessStatusCode)
            throw new HttpRequestException($"Halo Waypoint returned HTTP {(int)response.StatusCode}.");
        return JsonDocument.Parse(await response.Content.ReadAsStringAsync(cancellationToken));
    }

    private static bool IsRequestFailure(Exception ex, CancellationToken cancellationToken) =>
        ex is HttpRequestException or JsonException or InvalidDataException or KeyNotFoundException ||
        (ex is OperationCanceledException && !cancellationToken.IsCancellationRequested);

    private static int? ReadRank(JsonElement element)
    {
        long? rank = ReadLong(element, "skillRank");
        return rank is >= 1 and <= 50 ? (int)rank.Value : null;
    }

    private static string ReadText(JsonElement element, string name) =>
        element.ValueKind == JsonValueKind.Object && element.TryGetProperty(name, out var value) &&
        value.ValueKind is (JsonValueKind.String or JsonValueKind.Number) ? value.ToString() : "";

    private static long? ReadLong(JsonElement element, string name) =>
        element.ValueKind == JsonValueKind.Object && element.TryGetProperty(name, out var value) &&
        value.ValueKind == JsonValueKind.Number && value.TryGetInt64(out long number) ? number : null;
}
