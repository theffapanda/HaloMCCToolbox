using System.Net;
using HaloToolbox;

int failures = 0;
void Check(string name, bool ok)
{
    Console.WriteLine($"{(ok ? "PASS" : "FAIL")} {name}");
    if (!ok) failures++;
}

const string Record = """{"xuid":"2533274800000001","clanTag":"TEST","xp":500,"skillRank":50,"timePlayedSeconds":7200,"multiplayer":{"gamesPlayed":10,"wins":6,"losses":4,"kills":30,"deaths":20,"assists":5}}""";
const string Playlists = """{"ranked":[{"id":"H3TeamDoubles","name":"x","hopperStatName":"h3TeamDoubles0"},{"id":"H3HardcoreDoubles","name":"x","hopperStatName":"h3HardcoreDoubles1"},{"id":"bad","hopperStatName":"a,b"}]}""";

static string[] Names(Uri uri) => uri.Query["?hoppers=".Length..].Split(',');

// rank returns null to leave the entry's rank out; officialEcho answers with the official spelling.
Fake Server(Func<string, int?> rank, Func<string[], HttpStatusCode>? status = null, bool officialEcho = false, int? missing = 1) => new(uri =>
{
    if (uri.AbsolutePath.EndsWith("/service-record")) return (HttpStatusCode.OK, Record);
    if (uri.AbsolutePath.EndsWith("/playlists")) return (HttpStatusCode.OK, Playlists);
    var names = Names(uri);
    string Echo(string name) => !officialEcho ? name
        : name.Contains("team", StringComparison.OrdinalIgnoreCase) ? "h3TeamDoubles0" : "h3HardcoreDoubles1";
    var entries = names.Select(name =>
        "{\"hopperName\":\"" + Echo(name) + "\"" + ((name == "toolboxNoSuchStat0" ? missing : rank(name)) is { } value ? ",\"skillRank\":" + value + ",\"extra\":\"kept\"" : "") + "}");
    if (names.Contains("toolboxNoSuchStat0") && missing is null) return (HttpStatusCode.OK, "{\"skillRanks\":[]}");
    return (status?.Invoke(names) ?? HttpStatusCode.OK, "{\"skillRanks\":[" + string.Join(",", entries) + "]}");
});
Task<PlayerProfile> Pull(Fake server, string target = "Test Player") =>
    new PlayerProfileService(new HttpClient(server)).FetchAsync(target, "fake-token");
PlaylistRank Team(PlayerProfile p) => p.Ranks.Single(x => x.StatName == "h3TeamDoubles0");

var spellings = PlayerProfileService.AlteredSpellings("h3HardcoreDoubles1");
Check("both spellings from the reported case are tried",
    spellings.Contains("h3hardcoredoubles1") && spellings.Contains("h3hardcoreDoubles1"));
Check("the official spelling is not retried", !spellings.Contains("h3HardcoreDoubles1"));

var fake = Server(name => name switch { "h3TeamDoubles0" => 26, "h3teamdoubles0" => 2, "h3HardcoreDoubles1" => 25, _ => 1 });
var profile = await Pull(fake);
Check("service record is read",
    profile is { Xuid: "2533274800000001", Games: 10, OverallSkillRank: 50, Wins: 6, KillDeathRatio: 1.5 });
Check("a different altered rank is flagged",
    Team(profile) is { Rank: 26, IsMismatch: true } team && team.AlteredRanks.Single().Rank == 2);
Check("an altered rank of 1 is not treated as evidence",
    !profile.Ranks.Single(x => x.StatName == "h3HardcoreDoubles1").IsMismatch);
Check("flagged playlists come first", profile.Ranks[0].IsMismatch);
Check("unsafe stat names are skipped", profile.Ranks.Count == 2);
Check("the report lists both stats",
    profile.ToReport().Contains("ALTERED h3teamdoubles0: 2") && profile.ToReport().Contains("OFFICIAL h3TeamDoubles0: 26"));
Check("no request mixes spellings of one name", fake.Requests.Where(uri => uri.Query.Length > 0)
    .All(uri => Names(uri).Distinct(StringComparer.OrdinalIgnoreCase).Count() == Names(uri).Length));
Check("only authorized GET requests are sent", fake.OnlyAuthorizedGets);
Check("the gamertag is escaped", fake.Requests[0].AbsoluteUri.Contains("gt(Test%20Player)"));

var copies = Team(profile).Copies;
Check("the expanded view lists the official record, then the altered one",
    copies.Select(x => x.Kind).SequenceEqual(["OFFICIAL", "ALTERED"]) && copies[1].StatName == "h3teamdoubles0");
Check("every returned field is kept", copies.All(x => x.Fields.Contains("extra: kept")));
Check("any single flipped letter is tried", "h3TeamDoubles0".Where(char.IsLetter).Count() is var letters &&
    PlayerProfileService.AlteredSpellings("h3TeamDoubles0").Count(x => x.Zip("h3TeamDoubles0").Count(p => p.First != p.Second) == 1) == letters);
Check("the spelling found on a real locked player is tried",
    PlayerProfileService.AlteredSpellings("h3TeamDoubles0").Contains("h3teamDoubles0"));
var several = Team(await Pull(Server(name => name switch { "h3TeamDoubles0" => 26, "h3teamDoubles0" => 2, "h3TeamdoubleS0" => 9, "h3Teamdoubles0" => 4, _ => 1 })));
Check("several altered copies are all listed", several.AlteredRanks.Select(x => x.Rank).Order().SequenceEqual([2, 4]));
Func<string, int?> resetToOne = name => name == "h3TeamDoubles0" ? 26 : name == "h3teamDoubles0" ? 1 : null;
Check("a reset to 1 is flagged when missing stats return nothing",
    Team(await Pull(Server(resetToOne, missing: null))) is { IsMismatch: true } one && one.AlteredRanks.Single().Rank == 1);
Check("a reset to 1 is not flagged when missing stats also return 1",
    !Team(await Pull(Server(resetToOne, missing: 1))).IsMismatch);

Check("an altered copy with the same rank is labelled",
    Team(await Pull(Server(_ => 26, officialEcho: true))).Outcome == RankCheckOutcome.SameRank);
Check("a reply using the official spelling is still matched",
    Team(await Pull(Server(name => name == "h3teamdoubles0" ? 2 : 26, officialEcho: true))).IsMismatch);
Check("a missing rank is not shown as 1",
    Team(await Pull(Server(_ => null))) is { Rank: null, RankText: "No rank", Outcome: RankCheckOutcome.NothingFound });
Check("a failed spelling check says incomplete", Team(await Pull(Server(_ => 26,
    names => names.Contains("h3teamdoubles0") ? HttpStatusCode.BadRequest : HttpStatusCode.OK)))
    is { Rank: 26, Outcome: RankCheckOutcome.Incomplete });
Check("a rank outage keeps the service record",
    await Pull(Server(_ => 26, _ => HttpStatusCode.InternalServerError)) is { RanksLoaded: false, Games: 10 });

var xuidServer = Server(_ => 5);
await Pull(xuidServer, "2533274800000001");
Check("an XUID is looked up directly", xuidServer.Requests[0].AbsoluteUri.Contains("xuid(2533274800000001)"));

async Task<Exception?> Error(HttpStatusCode code)
{
    try { await Pull(new Fake(_ => (code, "{}"))); return null; }
    catch (Exception ex) { return ex; }
}
Check("a rejected token is reported", await Error(HttpStatusCode.Unauthorized) is PlayerProfileUnauthorizedException);
Check("an unknown player is reported", await Error(HttpStatusCode.NotFound) is KeyNotFoundException);

Console.WriteLine(failures == 0 ? "All player profile checks passed." : $"{failures} check(s) failed.");
return failures == 0 ? 0 : 1;

sealed class Fake(Func<Uri, (HttpStatusCode Code, string Body)> reply) : HttpMessageHandler
{
    public List<Uri> Requests { get; } = [];
    public bool OnlyAuthorizedGets { get; private set; } = true;

    protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        Requests.Add(request.RequestUri!);
        OnlyAuthorizedGets &= request.Method == HttpMethod.Get &&
            request.Headers.TryGetValues("X-343-Authorization-Spartan", out var values) && values.Single() == "fake-token";
        var (code, body) = reply(request.RequestUri!);
        return Task.FromResult(new HttpResponseMessage(code) { Content = new StringContent(body) });
    }
}
