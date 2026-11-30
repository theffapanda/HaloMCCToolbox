using System.Buffers.Binary;
using HaloToolbox;

string root = Path.Combine(AppContext.BaseDirectory, "TheaterStatsChecks-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(root);
int assertions = 0;
void Check(bool condition, string message)
{
    if (!condition) throw new Exception("FAIL: " + message);
    assertions++;
}

try
{
    const string Gt = "Test Tag";
    var t0 = new DateTime(2026, 11, 22, 18, 0, 0, DateTimeKind.Local);
    TheaterClip Clip(string game, string file) => new() { GameKey = game, FileName = file };
    TheaterFilmRef Film(string game, string file, DateTime at) => new($"{game}:{file}", game, at);
    MatchHistoryData Match(DateTime datePlayed, int seconds, string title, int k, int d, int a)
        => new(datePlayed, seconds, true, k, d, a, 0, 0, 0, title);
    TheaterPlayerStatsService Service(string name, string? carnage = null, string token = "token",
        Func<string, string, CancellationToken, Task<List<MatchHistoryData>>>? fetch = null)
        => new(Path.Combine(root, name + ".json"), carnage ?? Path.Combine(root, "no-carnage"), () => token,
               fetch ?? ((_, _, _) => Task.FromResult(new List<MatchHistoryData>())));
    TheaterStatsRefreshResult Run(TheaterPlayerStatsService s, string gt, params TheaterFilmRef[] films)
        => s.RefreshAsync(gt, films, CancellationToken.None).GetAwaiter().GetResult();

    // ── 1. Carnage report: start = write time − seconds played; GameEnum 2 = Halo 3 only ──
    {
        string carnage = Path.Combine(root, "carnage");
        Directory.CreateDirectory(carnage);
        string report = Path.Combine(carnage, "mpcarnagereport1_3528_0_0.xml");
        File.WriteAllText(report,
            "<?xml version=\"1.0\"?>\n<MultiplayerCarnageReport>\n  <GameEnum mGameEnum=\"2\"/>\n  <Players>\n" +
            "    <Player mGamertagText=\"Someone Else\" mKills=\"3\" mDeaths=\"9\" mAssists=\"1\" mSecondsPlayed=\"200\"/>\n" +
            $"    <Player mGamertagText=\"{Gt}\" mKills=\"18\" mDeaths=\"7\" mAssists=\"10\" mSecondsPlayed=\"367\"/>\n" +
            "  </Players>\n</MultiplayerCarnageReport>\n");
        // Real-world sample: film header 18:47:14, report written 18:53:39 after 367 s.
        var filmAt = t0.AddMinutes(47).AddSeconds(14);
        File.SetLastWriteTime(report, t0.AddMinutes(53).AddSeconds(39));

        var s = Service("carnage", carnage, token: "");
        var r = Run(s, "test tag", // gamertag match is case-insensitive
            Film("Halo3", "citadel.mov", filmAt),
            Film("HaloReach", "reach_same_time.mov", filmAt),
            Film("Halo3", "earlier.mov", filmAt.AddMinutes(-20)));

        Check(r.Status == TheaterStatsRefreshStatus.NoToken, "Missing token should be reported.");
        Check(r.NewlyMatched == 1, $"Carnage should match exactly one film, matched {r.NewlyMatched}.");
        var st = s.TryGetStats(Clip("Halo3", "citadel.mov"), Gt);
        Check(st is { Kills: 18, Deaths: 7, Assists: 10 }, "Carnage K/D/A must be the player's own line.");
        Check(st!.Source == "MCC carnage report", "Source should name the carnage report.");
        Check(s.TryGetStats(Clip("HaloReach", "reach_same_time.mov"), Gt) is null, "GameEnum 2 must not match a Reach film.");
        Check(s.TryGetStats(Clip("Halo3", "earlier.mov"), Gt) is null, "A film 20 min earlier must not match.");
        Check(s.TryGetStats(Clip("Halo3", "citadel.mov"), "Other Player") is null, "Stats are per gamertag.");
    }

    // ── 2. Waypoint, back-to-back games; datePlayed as END or START → calibration picks right ──
    foreach (bool datePlayedIsEnd in new[] { true, false })
    {
        var history = new List<MatchHistoryData>();
        var films = new List<TheaterFilmRef>();
        for (int i = 0; i < 6; i++)
        {
            var start = t0.AddMinutes(i * 9);          // 8-minute games, 1 minute apart
            const int dur = 8 * 60;
            history.Add(Match(datePlayedIsEnd ? start.AddSeconds(dur) : start, dur, "Halo3", 10 + i, 5, i));
            films.Add(Film("Halo3", $"game{i}.mov", start.AddSeconds(i % 2 == 0 ? 25 : -25))); // header jitter
        }
        // A Reach match overlapping game 2 must never be used for a Halo 3 film.
        history.Add(Match(t0.AddMinutes(18), 480, "HaloReach", 99, 99, 99));

        var s = Service("waypoint-" + (datePlayedIsEnd ? "end" : "start"),
            fetch: (_, _, _) => Task.FromResult(history));
        var r = Run(s, Gt, films.ToArray());
        string label = datePlayedIsEnd ? "datePlayed=end" : "datePlayed=start";

        Check(r.Status == TheaterStatsRefreshStatus.Ok, $"{label}: refresh should succeed.");
        Check(r.NewlyMatched == 6, $"{label}: all 6 films should match, matched {r.NewlyMatched}.");
        for (int i = 0; i < 6; i++)
        {
            var st = s.TryGetStats(Clip("Halo3", $"game{i}.mov"), Gt);
            Check(st is not null && st.Kills == 10 + i && st.Assists == i,
                $"{label}: game{i} got the wrong match (kills {st?.Kills}).");
        }
    }

    // ── 3. Persistence: a new instance reads saved stats without any fetch ──
    {
        var history = new List<MatchHistoryData> { Match(t0, 600, "Halo4", 21, 4, 6) };
        var s1 = Service("persist", fetch: (_, _, _) => Task.FromResult(history));
        Run(s1, Gt, Film("Halo4", "tower.mov", t0.AddSeconds(30)));

        var s2 = Service("persist", fetch: (_, _, _) => throw new Exception("must not fetch"));
        Check(s2.TryGetStats(Clip("Halo4", "tower.mov"), Gt) is { Kills: 21 }, "Saved stats must survive a restart.");
        var r = Run(s2, Gt, Film("Halo4", "tower.mov", t0.AddSeconds(30)));
        Check(r.Status == TheaterStatsRefreshStatus.Ok && r.NewlyMatched == 0,
            "Already-matched films must not trigger a Waypoint fetch.");
    }

    // ── 4. Expired token: reported, nothing invented ──
    {
        var s = Service("expired", fetch: (_, _, _) => throw new UnauthorizedAccessException());
        var r = Run(s, Gt, Film("Halo3", "x.mov", t0));
        Check(r.Status == TheaterStatsRefreshStatus.TokenExpired, "401 should map to TokenExpired.");
        Check(s.TryGetStats(Clip("Halo3", "x.mov"), Gt) is null, "No stats without a source.");
    }

    // ── 5. No match outside the tolerance (old film beyond Waypoint's window, or 4 min off) ──
    {
        var history = new List<MatchHistoryData> { Match(t0, 600, "Halo3", 5, 5, 5) };
        var s = Service("tolerance", fetch: (_, _, _) => Task.FromResult(history));
        var r = Run(s, Gt, Film("Halo3", "old.mov", t0.AddDays(-30)), Film("Halo3", "near.mov", t0.AddMinutes(4)));
        Check(r.NewlyMatched == 0, "Films more than 3 minutes from any match start must stay blank.");
    }

    // ── 6. Film decoding: K/D/A read straight from a Halo 3 film's statborg stream ──
    {
        var roster = new[] { new HaloToolbox.Checks.SyntheticFilm.Slot(0, "Someone"), new HaloToolbox.Checks.SyntheticFilm.Slot(3, Gt) };
        HaloToolbox.Checks.SyntheticFilm.StatUpdate U(bool fin, params (int Slot, int K, int D, int A)[] lines)
            => new(lines.ToDictionary(l => l.Slot, l => HaloToolbox.Checks.SyntheticFilm.Channels(l.K * 10, l.K, l.D, l.A)), fin);
        byte[] film = HaloToolbox.Checks.SyntheticFilm.Build(roster, new[]
        {
            U(false, (0, 1, 0, 0)), null, U(false, (3, 4, 2, 1)),
            U(true, (0, 9, 5, 2), (3, 12, 6, 3)),
            U(false, (3, 99, 99, 99)),           // after the final scoreboard: ignored
        });
        var stats = Halo3FilmStatsReader.Read(film);
        Check(stats.Records == 5 && stats.Finalized, "Synthetic film should decode 5 records and be finalized.");
        var me = stats.Players.Single(p => p.Gamertag == Gt);
        Check(me is { Slot: 3, Kills: 12, Deaths: 6, Assists: 3, Score: 120 }, $"Film K/D/A should freeze at the final scoreboard, got {me}.");
        Check(stats.Players.Single(p => p.Slot == 0) is { Kills: 9, Deaths: 5 }, "Other slots decode independently.");

        var corrupt = (byte[])film.Clone();
        corrupt[0x220] ^= 1;
        bool threw = false;
        try { Halo3FilmStatsReader.Read(corrupt); } catch (InvalidDataException) { threw = true; }
        Check(threw, "A tick-count mismatch must be rejected, not guessed.");

        string dir = Path.Combine(root, "films");
        Directory.CreateDirectory(dir);
        string path = Path.Combine(dir, "citadel.mov");
        File.WriteAllBytes(path, film);
        string bad = Path.Combine(dir, "broken.mov");
        File.WriteAllBytes(bad, corrupt);

        var s = Service("films", token: "", fetch: (_, _, _) => throw new Exception("No network for H3 films."));
        var r = Run(s, Gt, new TheaterFilmRef("Halo3:citadel.mov", "Halo3", t0, path),
                           new TheaterFilmRef("Halo3:broken.mov", "Halo3", t0.AddDays(-2), bad));
        Check(r.NewlyMatched == 1, $"Exactly the readable film should match, matched {r.NewlyMatched}.");
        var st = s.TryGetStats(Clip("Halo3", "citadel.mov"), Gt);
        Check(st is { Kills: 12, Deaths: 6, Assists: 3 } && st.Source == "the theater film", "Film stats should be stored with the film as source.");
        Check(s.TryGetStats(Clip("Halo3", "broken.mov"), Gt) is null, "An undecodable film stays blank.");

        var s2 = Service("films-other", token: "");
        Run(s2, "Not Here", new TheaterFilmRef("Halo3:citadel.mov", "Halo3", t0, path));
        Check(s2.IsNotInFilm("Not Here", "Halo3:citadel.mov") && s2.TryGetStats(Clip("Halo3", "citadel.mov"), "Not Here") is null,
            "A gamertag missing from the roster is marked not-in-film.");
    }

    // ── 7. Reach / Halo 4 / H2A: incident counts for the player who saved the film ──
    {
        const uint K = HaloToolbox.Checks.SyntheticHalo4Film.Kill, D = HaloToolbox.Checks.SyntheticHalo4Film.Death,
                   A = HaloToolbox.Checks.SyntheticHalo4Film.Assist, W = HaloToolbox.Checks.SyntheticHalo4Film.GameOverWin,
                   H = HaloToolbox.Checks.SyntheticHalo4Film.Other;
        HaloToolbox.Checks.SyntheticHalo4Film.Incident I(uint id, int c, int e, int seq) => new(id, c, e, seq);
        var roster = new[] { (2, Gt, 0x0009000000000002UL), (5, "Rival", 0x0009000000000005UL) };
        var updates = new[]
        {
            new[] { I(K, 2, 5, 0), I(D, 5, 2, 1), I(H, 2, 5, 2) },      // I kill Rival (Halo 4 death: cause = victim)
            Array.Empty<HaloToolbox.Checks.SyntheticHalo4Film.Incident>(),
            new[] { I(K, 5, 2, 3), I(D, 2, 5, 4), I(A, 2, 5, 5) },      // Rival kills me; an assist of mine
            new[] { I(K, 2, 5, 0 + 3) },                                 // resent sequence 3: ignored
            new[] { I(K, 2, 5, 6), I(W, -1, -1, 7) },
        };
        IReadOnlyDictionary<uint, string> Names(string map) => HaloToolbox.Checks.SyntheticHalo4Film.MapNames;
        byte[] mine = HaloToolbox.Checks.SyntheticHalo4Film.Build(roster, 0x0009000000000002UL, updates);
        var st = OtherFilmStatsReader.Read(mine, Names);
        Check(st.GameKey == "Halo4" && st.Map == "synthetic" && st.Records == 5, "Synthetic Halo 4 film should decode.");
        Check(st.Recorder.Gamertag == Gt && st.Kills == 2 && st.Deaths == 1 && st.Assists == 1 && st.Finished,
            $"Recorder K/D/A from incidents should be 2/1/1 finished, got {st.Kills}/{st.Deaths}/{st.Assists} {st.Finished}.");

        byte[] theirs = HaloToolbox.Checks.SyntheticHalo4Film.Build(roster, 0x0009000000000005UL, updates);
        var other = OtherFilmStatsReader.Read(theirs, Names);
        Check(other.Recorder.Gamertag == "Rival" && other.Kills == 1 && other.Deaths == 1 && other.Assists == 0,
            "Stats follow the film's saver, by slot.");

        var bad = (byte[])mine.Clone();
        BinaryPrimitives.WriteInt32LittleEndian(bad.AsSpan(0x30 + 0x100 + 0x11c), 4);
        bool threw = false;
        try { OtherFilmStatsReader.Read(bad, Names); } catch (InvalidDataException) { threw = true; }
        Check(threw, "An update-count mismatch must be rejected, not guessed.");

        // Service: without the MCC maps the film can't be named, so it stays unresolved for the fallbacks.
        string dir = Path.Combine(root, "h4");
        Directory.CreateDirectory(dir);
        string path = Path.Combine(dir, "tower.mov");
        File.WriteAllBytes(path, mine);
        var s = Service("h4", token: "");
        var r = Run(s, Gt, new TheaterFilmRef("Halo4:tower.mov", "Halo4", t0, path));
        Check(r.NewlyMatched == 0 && !s.HasStats(Gt, "Halo4:tower.mov"), "No map table: no stats, nothing stored.");
    }

    Console.WriteLine($"Theater stats checks passed ({assertions} assertions).");
}
finally
{
    try { Directory.Delete(root, recursive: true); } catch { }
}
