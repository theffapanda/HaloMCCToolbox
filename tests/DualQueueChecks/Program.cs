using System.Text.Json.Nodes;
using HaloToolbox;

// Drives DualQueue the way the proxy does, with a fake Xbox and a fake MCC. Sends nothing.
int failed = 0;

async Task Check(string name, Func<World, Task> act, Func<World, bool> expect, TimeSpan? window = null, TimeSpan? returnWait = null)
{
    using var w = new World(window, returnWait);
    await act(w);
    await w.Idle();
    // Whatever happened, the Toolbox must not leave its own search or an unused seat behind.
    bool tidy = !w.Tickets.Keys.Any(World.IsToolbox) && !w.Sessions.Keys.Any(World.IsToolbox) && w.SeatIn8v8 == w.MccIn8v8;
    bool ok = expect(w) && tidy && !w.TimedOut;
    Console.WriteLine($"{(ok ? "PASS" : "FAIL")}  {name}  [{w.Queue.Status}]");
    if (ok) return;
    failed++;
    Console.WriteLine($"      tidy={tidy} seat8={w.SeatIn8v8} mcc8={w.MccIn8v8} mcc4={w.MccIn4v4} timedOut={w.TimedOut}");
    lock (w.Log) foreach (string line in w.Log) Console.WriteLine("      " + line);
}

// Every live case starts the same way: learned settings, then MCC searches and the Toolbox adds 8v8.
async Task Both(World w) { w.Learn(); w.Search(); await w.Until(() => w.Has8v8Search); }

await Check("8v8 first: MCC is moved",
    async w => { await Both(w); w.Match8v8("other"); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && !w.MccIn4v4 && !w.SeatIn4v4);
await Check("4v4 first: 8v8 cancelled",
    async w => { await Both(w); w.Match4v4(); w.MccReads(); },
    w => w.MccIn4v4 && !w.MccIn8v8);
await Check("both at once, MCC sees 4v4 first",
    async w => { await Both(w); w.BeforeDelete = () => { w.Match4v4(); w.MccReads(); }; w.Match8v8("other"); await w.Until(() => w.MccIn4v4 || w.MccIn8v8); },
    w => w.MccIn4v4 != w.MccIn8v8 && w.SeatIn4v4 == w.MccIn4v4);
await Check("after switching, MCC's own new search finds a different match: it still gets the announced one, and the other seat is given back",
    async w => { await Both(w); w.BeforeNudge = () => { w.Match4v4(); w.MccReads(); }; w.Match8v8("other"); await w.Until(() => w.MccIn4v4 || w.MccIn8v8); await w.Until(() => !w.SeatIn4v4); },
    w => w.MccIn8v8 && !w.MccIn4v4 && !w.SeatIn4v4 && w.Queue.OwnMatch is null && w.LoggedPart("It gets the announced one instead"));
await Check("after switching, MCC's own find is seen first by the Toolbox: MCC still gets the announced one",
    async w => { await Both(w); w.BeforeDelete = () => w.Match4v4(); w.Match8v8("other"); await w.Until(() => w.MccIn4v4 || w.MccIn8v8); await w.Until(() => !w.SeatIn4v4); },
    w => w.MccIn8v8 && !w.MccIn4v4 && !w.SeatIn4v4);
await Check("MCC's own search wins before any switch: no different-match notice",
    async w => { await Both(w); w.Match4v4(); w.MccReads(); },
    w => w.MccIn4v4 && w.Queue.OwnMatch is null && w.Queue.Status.StartsWith("4v4 matched first in MCC"));
await Check("both at once, MCC sees 8v8 first",
    async w => { await Both(w); w.BeforeDelete = () => { w.MccReads(); w.Match4v4(); }; w.Match8v8("other"); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && !w.MccIn4v4 && !w.SeatIn4v4);
await Check("player does not switch: seat given back, MCC keeps searching",
    async w => { w.PlayerSwitches = false; await Both(w); w.Match8v8("other"); await w.Until(() => w.Queue.Status.Contains("given back")); },
    w => w.Tickets.Count == 1 && !w.MccIn8v8 && !w.MccDone);
await Check("player cancels but searches the old size: seat given back",
    async w => { w.PlayerSwitches = false; await Both(w); w.Match8v8("other"); await w.Until(() => w.Asked); w.MccCancels(); w.Search(); await w.Until(() => !w.SeatIn8v8 && w.Has8v8Search); w.MccCancels(); },
    w => w.Tickets.Count == 0 && !w.MccIn8v8);
await Check("MCC's own match arrives while the other is held: seat given back",
    async w => { w.PlayerSwitches = false; await Both(w); w.Match8v8("other"); await w.Until(() => w.Asked); w.Match4v4(); w.MccReads(); },
    w => w.MccIn4v4 && !w.MccIn8v8);
await Check("player cancels",
    async w => { await Both(w); w.MccCancels(); },
    w => w.Tickets.Count == 0);
await Check("player cancels and stops while a match is held",
    async w => { w.PlayerSwitches = false; await Both(w); w.Match8v8("other"); await w.Until(() => w.Asked); w.HeldSize = w.Queue.Held?.Queue; w.MccCancels(); await w.Until(() => w.Queue.Status.Contains("given back")); },
    w => w.Tickets.Count == 0 && w.HeldSize == "8v8" && w.Queue.Held is null);
await Check("panel shows both searches as Xbox reports them",
    async w => { await Both(w); await w.Until(() => w.Queue.Queues.All(q => q.State == "searching" && q.ConfirmedAt is not null)); w.Rows = [.. w.Queue.Queues]; w.Queue.SetEnabled(false); },
    w => w.Rows is [{ Name: "4v4" }, { Name: "8v8" }] && w.Rows[1].Modes == "Halo 3: BR Slayer, Snipers" && w.Rows[0].Ticket != w.Rows[1].Ticket &&
         w.Queue.Queues.All(q => q.State is "stopped" or "cancelled"));
await Check("match count comes from Xbox",
    async w => { await Both(w); w.Match8v8("other"); await w.Until(() => w.MccIn8v8); w.Count = await w.Queue.CountMatchesAsync(default); },
    w => w.Count == 1);
await Check("MCC ignores the 8v8 match",
    async w => { w.MccJoins8v8 = false; await Both(w); w.Match8v8("other"); await w.Until(() => w.Queue.Status.Contains("did not join")); },
    w => !w.MccIn8v8);
await Check("MCC cannot connect: leave allowed, stays on",
    async w => { await Both(w); w.Match8v8("other"); await w.Until(() => w.Queue.Status.Contains("connecting")); w.MccLeaves8v8(); },
    w => !w.SeatIn8v8 && w.Queue.Enabled && w.Queue.Status.Contains("stays on"));
await Check("host leaves: leave allowed, stays on",
    async w => { await Both(w); w.Match8v8("other"); await w.Until(() => w.Queue.Status.Contains("connecting")); w.MccReads8v8(hostGone: true); w.MccLeaves8v8(); },
    w => !w.SeatIn8v8 && w.Queue.Enabled && w.Queue.Status.Contains("broke up") && w.Logged("8v8 match at"));
await Check("host still there: counts as a failed connection",
    async w => { await Both(w); w.Match8v8("other"); await w.Until(() => w.Queue.Status.Contains("connecting")); w.MccReads8v8(hostGone: false); w.MccLeaves8v8(); },
    w => w.Queue.Enabled && w.Queue.Status.Contains("could not connect"));
await Check("after a failed connection MCC's next search runs every queue again, and the same match is not taken twice",
    async w => { await Both(w); w.Match8v8("other"); await w.Until(() => w.Queue.Status.Contains("connecting")); w.MccLeaves8v8(); w.Search(); await w.Until(() => w.Has8v8Search); w.Match8v8("other"); await w.Until(() => w.LoggedPart("could not connect to. That seat")); },
    w => !w.SeatIn8v8 && !w.MccIn8v8 && w.Queue.Enabled);
await Check("normal join is only logged: rejoin protection still applies",
    async w => { await Both(w); w.Match4v4(); w.MccReads(); w.NormalIsSwap = w.Queue.WasHandedOver(w.MatchUri("m4")); w.Queue.ObserveSessionPut(w.MatchUri("m4"), World.LeaveBody); },
    w => !w.NormalIsSwap && w.Queue.Enabled && w.Logged("MCC joined a match by itself") && w.Logged("MCC left the Normal match"));
await Check("MCC leaves after playing: leave allowed, stays on",
    async w => { await Both(w); w.Match8v8("other"); await w.Until(() => w.Queue.Status.Contains("connecting")); await Task.Delay(350); w.MccLeaves8v8(); },
    w => !w.SeatIn8v8 && w.Queue.Enabled);
await Check("Xbox refuses the 8v8 search",
    async w => { w.Refuse8v8 = true; w.Learn(); w.Search(); await w.Until(() => w.Queue.Status.Contains("refused")); },
    w => w.Tickets.Count == 1);
await Check("MCC searches again",
    async w => { await Both(w); w.MccCancels(); w.Search(); await w.Until(() => w.Has8v8Search); w.Match8v8("other"); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8);
await Check("shut down while searching",
    async w => { await Both(w); w.Queue.Shutdown(TimeSpan.FromSeconds(3)); },
    w => w.Tickets.Count == 1);
await Check("not learned: 4v4 only",
    w => { w.Queue.SetEnabled(true); w.Search(); return Task.CompletedTask; },
    w => w.Tickets.Count == 1 && w.ToolboxCalls == 0);
await Check("old MCC build: 4v4 only",
    w => { w.Learn("1_0"); w.Search(); return Task.CompletedTask; },
    w => w.ToolboxCalls == 0 && w.Queue.Status.Contains("Not included: 8v8"));
await Check("off: nothing sent or changed",
    w => { w.Learn(); w.Queue.SetEnabled(false); w.Search(); w.Match4v4(); w.MccReads(); return Task.CompletedTask; },
    w => w.ToolboxCalls == 0 && w.MccIn4v4);

// The other direction: MCC searches 8v8 and the Toolbox adds 4v4. In the fake, "m8"/SeatIn8v8 is whatever the Toolbox found.
async Task Reverse(World w) { w.Learn(hopper: World.Four); w.Search(hopper: World.Eight); await w.Until(() => w.HasToolboxSearch(World.Four)); }
await Check("reverse: 4v4 first, MCC is moved",
    async w => { await Reverse(w); w.Match8v8("other"); await w.Until(() => w.MccIn8v8 && w.Queue.Status.Contains("4v4 seat")); },
    w => w.MccIn8v8 && !w.SeatIn4v4 && w.Queue.Queues is [{ Name: "4v4" }, { Name: "4v4" }]);
await Check("reverse: 8v8 first, 4v4 cancelled",
    async w => { await Reverse(w); w.Match4v4(); w.MccReads(); },
    w => w.MccIn4v4 && !w.MccIn8v8 && w.Queue.Status.StartsWith("8v8 matched first"));
await Check("reverse: player cancels",
    async w => { await Reverse(w); w.MccCancels(); },
    w => w.Tickets.Count == 0);
await Check("reverse: MCC cannot connect, leave allowed, then off",
    async w => { await Reverse(w); w.Match8v8("other"); await w.Until(() => w.Queue.Status.Contains("connecting")); w.MccReads8v8(hostGone: false); w.MccLeaves8v8(); },
    w => !w.SeatIn8v8 && w.Queue.Enabled && w.Queue.Status.Contains("could not connect to the 4v4 match"));
await Check("switching direction needs one search of each",
    async w =>
    {
        w.Queue.SetEnabled(true);
        w.Search(); w.MccCancels();
        w.Search(hopper: World.Eight); await w.Until(() => w.HasToolboxSearch(World.Four)); w.MccCancels();
        w.Search(); await w.Until(() => w.HasToolboxSearch(World.Eight)); w.MccCancels();
    },
    w => w.Tickets.Count == 0 && w.Queue.Status.StartsWith("Ready. Search one of these"));
await Check("a playlist the Toolbox does not know is left alone",
    w => { w.Learn(); w.Learn(hopper: World.Four); w.Search(hopper: "Cascade8PTeamRanked"); return Task.CompletedTask; },
    w => w.ToolboxCalls == 0 && w.Tickets.Count == 1);

await Check("MCC is told the queue the match really came from",
    async w => { await Reverse(w); w.Match8v8("other"); await w.Until(() => w.MccIn8v8); },
    w => w.ToldQueue == World.Four && w.ToldTicket is { } ticket && World.IsToolbox(ticket) && w.Queue.Connecting is null);
await Check("MCC's own match keeps its own queue label",
    async w => { await Reverse(w); w.Match4v4(); w.MccReads(); },
    w => w.ToldQueue == World.Eight && !World.IsToolbox(w.ToldTicket!));

// Several queues at once.
async Task Four(World w, int squad = 1)
{
    foreach (string hopper in new[] { World.Two, World.Eight, World.Ffa, World.Infection }) w.Learn(hopper: hopper);
    w.Queue.Select(["2v2", "4v4", "8v8", "ffa", "infection"]);
    w.Search(squad);
    int fits = squad == 1 ? 4 : w.Expected;
    await w.Until(() => w.ToolboxHoppers.Length == fits && w.Queue.Queues.Count(q => q.State == "searching") == fits + 1);
}
await Check("five queues: a later one matches, MCC is moved, the rest are cancelled",
    async w => { await Four(w); w.MatchIn(World.Infection); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && w.ToldQueue == World.Infection && w.Queue.Queues.Count == 5);
await Check("five queues: player does not switch, every search ends",
    async w => { w.PlayerSwitches = false; await Four(w); w.MatchIn(World.Two); await w.Until(() => w.Queue.Status.Contains("given back")); },
    w => w.Tickets.Count == 1 && !w.MccIn8v8);
await Check("five queues: MCC's own matches first",
    async w => { await Four(w); w.Match4v4(); w.MccReads(); },
    w => w.MccIn4v4 && w.Tickets.Count == 0);
await Check("five queues: player cancels",
    async w => { await Four(w); w.MccCancels(); },
    w => w.Tickets.Count == 0);
await Check("one queue refused: the others carry on",
    async w => { w.Refused.Add(World.Two); w.Learn(hopper: World.Two); w.Learn(); w.Queue.Select(["2v2", "8v8"]); w.Search(); await w.Until(() => w.Has8v8Search); w.MatchIn(World.Eight); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && w.Queue.Queues.Any(q => q.State == "refused"));
await Check("only ticked queues are searched",
    async w => { w.Learn(); w.Learn(hopper: World.Two); w.Queue.Select(["2v2"]); w.Search(); await w.Until(() => w.ToolboxHoppers.Length == 1); w.Found = w.ToolboxHoppers; w.MccCancels(); },
    w => w.Found is [World.Two]);
await Check("a queue not learned yet is named, the others run",
    async w => { w.Learn(); w.Queue.Select(["2v2", "8v8"]); w.Search(); await w.Until(() => w.Has8v8Search && w.Queue.Status.Contains("Not included: 2v2")); w.StillSearching = true; w.MccCancels(); },
    w => w.StillSearching);
await Check("searches are paced to Xbox's limit",
    async w =>
    {
        var social = DualQueue.All.Where(q => !q.Ranked).ToList();
        foreach (var queue in social) w.Learn(hopper: queue.Hopper);
        w.Queue.Select(social.Select(q => q.Key));
        w.Search(); await w.Until(() => w.ToolboxHoppers.Length == 7); w.MccCancels();
    },
    // Xbox allows 10 search requests per window. MCC searches from its own queue here, so 3 are kept free for it.
    w => w.Tickets.Count == 0 && w.Submitted.Count == 7 && w.Submitted[5] - w.Submitted[0] < 200 && w.MostSearchCallsWithin(300) <= 7, TimeSpan.FromMilliseconds(300));
// Every queue ticked, ranked too: more than fits in one of Xbox's windows.
async Task Everything(World w, bool idle)
{
    foreach (var queue in DualQueue.All) w.Learn(hopper: queue.Hopper, title: queue.Title ?? "x");
    w.Queue.Select(DualQueue.All.Select(q => q.Key));
    await Task.Delay(400); // learning made search requests of MCC's own, which count too: let them leave the window
    if (idle) w.Problem = w.Queue.StartIdle(); else w.Search();
    int wanted = DualQueue.All.Length - (idle ? 0 : 1);
    await w.Until(() => w.Submitted.Count == wanted);
    w.Found = [.. w.ToolboxHoppers];
    if (idle) w.Queue.StopIdle(); else w.MccCancels();
}
await Check("from the menu: eight searches go in together, the rest when Xbox's window has room again",
    w => Everything(w, idle: true),
    w => w.Problem is null && w.Found.Length == DualQueue.All.Length && w.Submitted[7] - w.Submitted[0] < 200 && w.Submitted[8] - w.Submitted[0] >= 250 && w.MostSearchCallsWithin(300) <= 8,
    TimeSpan.FromMilliseconds(300));
// MCC's own search was one request, and its cancel, its new search and the cancel of that one may follow: six are left.
await Check("beside MCC's own search: six go in together, and never more than seven requests in a window",
    w => Everything(w, idle: false),
    w => w.Found.Length == DualQueue.All.Length - 1 && w.Submitted[5] - w.Submitted[0] < 200 && w.Submitted[6] - w.Submitted[0] >= 250 && w.MostSearchCallsWithin(300) <= 7,
    TimeSpan.FromMilliseconds(300));
await Check("Xbox's 5-minute limit: searches wait while MCC's own requests have used it up",
    async w =>
    {
        for (int i = 0; i < 45; i++) w.Learn(); // 90 search requests by MCC itself
        w.Queue.Select(["8v8"]);
        long began = Environment.TickCount64;
        w.Search(); await w.Until(() => w.Has8v8Search);
        w.Waited = Environment.TickCount64 - began;
        w.MccCancels();
    },
    w => w.Waited >= 1500 && w.LoggedPart("in 5 minutes"), TimeSpan.FromMilliseconds(100)); // the long window is 20 short ones: 2 s here
await Check("Xbox answers 429: the search is sent again after a pause, not given up",
    async w => { w.Throttled = 1; w.Learn(); w.Search(); await w.Until(() => w.Has8v8Search); w.Waited = w.Submitted[0] - w.FirstThrottle; w.MatchIn(World.Eight); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && w.Waited >= 250 && w.LoggedPart("too many search requests in 15 seconds") && !w.Queue.Queues.Any(q => q.State == "refused"), TimeSpan.FromMilliseconds(300));

// Parties: the copied search must hold every friend's seat.
await Check("party of 2: every queue runs from the solo settings, 2v2 too, with the friend's seat",
    async w => { w.Expected = 4; await Four(w, squad: 2); w.Found = w.ToolboxHoppers; w.MatchIn(World.Eight); await w.Until(() => w.MccIn8v8); },
    w => w.Found.Contains(World.Two) && w.Created.All(c => c.Contains("friend0")) && w.MccIn8v8 && w.LoggedPart("party of 2"));

// Queues MCC has never searched on this PC: built from the listed stamp and the player's settings from a queue it did search.
await Check("a queue MCC never searched is searched with built settings",
    async w => { w.Learn(build: DualQueue.StampBuild); w.Queue.Select(["2v2", "8v8"]); w.Search(build: DualQueue.StampBuild); await w.Until(() => w.ToolboxHoppers.Length == 2); w.MccCancels(); },
    w => w.Posted.Single(p => p.Hopper == World.Two).Attributes is var a && (string)a["GameMode"]! == "926587023-$MATCH_COMPOSER_CAP-default-22d8402b58ba53e0-1_3528_0_0" &&
         (string)a["AllowedInputDevices"]![0]! == "HaveGamepad" && (string)a["AllowedPlatforms"]![0]! == "HavePC" && (string)a["PartyID"]! == "9" &&
         (double)a["AverageGroupSkillPercentile"]! is > 0.446 and < 0.447 && (int)a["AverageGroupSkillLevel"]! == 1 && DualQueue.ModesOf(a).Count() == 20 &&
         !w.Queue.Status.Contains("Not included"));
await Check("built settings: the chosen modes are the ones searched",
    async w => { w.Learn(build: DualQueue.StampBuild); w.Queue.Select(["2v2"], new Dictionary<string, string[]> { ["2v2"] = ["Halo3_brSlayer"] }); w.Search(build: DualQueue.StampBuild); await w.Until(() => w.ToolboxHoppers.Length == 1); w.MccCancels(); },
    w => ModesSent(w, World.Two) is ["Halo3_brSlayer"]);
await Check("built settings: a ranked playlist is never built",
    async w => { w.Learn(build: DualQueue.StampBuild); w.Queue.Select(["h3-slayer", "8v8"]); w.Search(build: DualQueue.StampBuild); await w.Until(() => w.Has8v8Search && w.Queue.Status.Contains("Not included: Ranked H3 Team Slayer")); w.Found = w.ToolboxHoppers; w.MccCancels(); },
    w => w.Found is [World.Eight]);
await Check("built settings: a queue without input matching never gets the Have settings, so nothing is built from these",
    async w => { w.Learn(build: DualQueue.StampBuild); w.Queue.Select(["infection", "8v8"]); w.Search(build: DualQueue.StampBuild); await w.Until(() => w.Has8v8Search && w.Queue.Status.Contains("Not included: Infection")); w.Found = w.ToolboxHoppers; w.MccCancels(); },
    w => w.Found is [World.Eight]);
await Check("built settings: before any search the tab asks for one search of any queue, afterwards every social queue is ready",
    w => { w.Queue.SetEnabled(true); w.Queue.Select(["2v2", "ffa"]); w.Told = w.Queue.Status; w.Learn(build: DualQueue.StampBuild); return Task.CompletedTask; },
    w => w.Told.StartsWith("Search any queue once in MCC") && w.Queue.SearchedBefore &&w.Queue.LearnedModes(Queue("2v2"), 1)!.Length == 20 &&
         w.Queue.LearnedModes(Queue("ffa"), 3)!.Length == 41 && w.Queue.LearnedModes(Queue("h3-slayer"), 1) is null && w.Queue.Status.StartsWith("Ready."));
await Check("built settings: MCC's own search after the switch replaces them",
    async w => { w.Learn(build: DualQueue.StampBuild); w.Queue.Select(["2v2", "8v8"]); w.Search(build: DualQueue.StampBuild); await w.Until(() => w.ToolboxHoppers.Length == 2); w.MatchIn(World.Two); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && w.Queue.LearnedModes(Queue("2v2"), 1) is ["Halo3_brSlayer", "Halo3_snipers"]);
await Check("party of 2: 2v2 runs once learned as a pair",
    async w => { w.Learn(hopper: World.Two, squad: 2); w.Expected = 4; await Four(w, squad: 2); w.MatchIn(World.Two); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && w.ToldQueue == World.Two);
await Check("party of 5: 2v2 is left out",
    async w => { w.Learn(hopper: World.Four); w.Learn(hopper: World.Two); w.Learn(hopper: World.Ffa); w.Queue.Select(["2v2", "4v4", "8v8", "ffa"]); w.Search(5, World.Eight); await w.Until(() => w.ToolboxHoppers.Length == 1); w.Found = w.ToolboxHoppers; w.MccCancels(); },
    w => w.Found is [World.Ffa] && w.Created.Count == 1);
await Check("party of 5 with only small queues ticked: 8v8 only",
    w => { w.Learn(hopper: World.Four); w.Queue.Select(["4v4", "8v8"]); w.Search(5, World.Eight); return Task.CompletedTask; },
    w => w.ToolboxCalls == 0 && w.Queue.Status.Contains("fits a party of 5"));
await Check("someone leaves the party while a match is held: seats given back",
    async w => { w.SwitchPartyChange = -1; w.Expected = 4; await Four(w, squad: 2); w.MatchIn(World.Eight); await w.Until(() => w.Asked && !w.SeatIn8v8); w.PlayerSwitches = false; w.MccCancels(); },
    w => !w.MccIn8v8);
await Check("party settings never replace the solo ones",
    w => { w.Learn(build: "1_1"); w.Learn(build: "2_2", squad: 3); w.Search(); return w.Until(() => w.Has8v8Search).ContinueWith(_ => { w.StillSearching = w.Has8v8Search; w.MccCancels(); }); },
    w => w.StillSearching);
await Check("MCC's search was not seen: nothing is sent",
    w => { w.Learn(); w.Seen = false; w.Search(); return Task.CompletedTask; },
    w => w.ToolboxCalls == 0);

// Games and modes chosen in the Toolbox.
DualQueue.SocialQueue Queue(string key) => DualQueue.All.Single(q => q.Key == key);
string[] ModesSent(World w, string hopper) { lock (w.Log) return [.. w.Posted.Where(p => p.Hopper == hopper).SelectMany(p => DualQueue.ModesOf(p.Attributes))]; }
await Check("chosen modes are searched, not the ones MCC last used",
    async w => { w.Learn(); w.Queue.Select(["8v8"], new Dictionary<string, string[]> { ["8v8"] = ["Halo4_heavies", "Halo2_flagBomb"] }); w.Search(); await w.Until(() => w.Has8v8Search); w.MccCancels(); },
    w => ModesSent(w, World.Eight) is ["Halo2_flagBomb", "Halo4_heavies"]);
await Check("modes the queue does not offer are dropped",
    async w => { w.Learn(); w.Queue.Select(["8v8"], new Dictionary<string, string[]> { ["8v8"] = ["Halo1_heavies", "Halo3_heavies", "Halo3_oldFeatured"] }); w.Search(); await w.Until(() => w.Has8v8Search); w.MccCancels(); },
    w => ModesSent(w, World.Eight) is ["Halo3_heavies"]);
await Check("a queue with no modes ticked is not searched",
    w => { w.Learn(); w.Queue.Select(["8v8"], new Dictionary<string, string[]> { ["8v8"] = [] }); w.Search(); return Task.CompletedTask; },
    w => w.ToolboxCalls == 0);
await Check("a featured mode MCC searched is offered, and stays after a search without it",
    w => { w.Modes = ["Halo3_brSlayer", "Halo3_grifballFeatured"]; w.Learn(); w.Modes = ["Halo3_brSlayer"]; w.Learn(); return Task.CompletedTask; },
    w => w.Queue.Options(Queue("8v8")).Contains("Halo3_grifballFeatured") && !w.Queue.Options(Queue("4v4")).Contains("Halo3_grifballFeatured") &&
         DualQueue.ModeName("grifballFeatured") == "Grifball (featured)" && DualQueue.ModeName("escalationSlayerFeatured") == "Escalation slayer (featured)");
// MCC's own schedule and playlist database, cut down to three weeks and a few playlists.
const string ScheduleFile = """
    {"FallbackCollectionName":"Base","HopperCollectionDefinitions":{
      "Base":{"Base":{"AvailableMixTags":["brSlayer","snipers"],"AvailableHoppers":["MEDIUM","RUMBLE","H3Ranked"]}},
      "RankedA":{"Inherits":"Base","Additions":{"AvailableHoppers":["H2A"]}},
      "GrifballWeek":{"Inherits":"RankedA","Additions":{"AvailableMixTags":["grifballFeatured"]}},
      "RaceWeek":{"Inherits":"Base","Additions":{"AvailableMixTags":["rocketRaceFeatured"],"AvailableHoppers":["MULTI"]}},
      "FiestaWeek":{"Inherits":"RankedA","Additions":{"AvailableMixTags":["fiestaFeatured"]},"Subtractions":{"AvailableMixTags":["snipers"]}}},
     "HopperSchedule":[
      {"StartDateUtc":"2026-12-16T17:00:00Z","EndDateUtc":"2026-12-23T16:59:59Z","HopperCollection":"GrifballWeek"},
      {"StartDateUtc":"2026-12-23T17:00:00Z","EndDateUtc":"2026-12-30T16:59:59Z","HopperCollection":"RaceWeek"},
      {"StartDateUtc":"2026-12-30T17:00:00Z","EndDateUtc":"2027-01-06T16:59:59Z","HopperCollection":"FiestaWeek"}]}
    """;
const string DatabaseFile = """
    <?xml version='1.0' encoding="utf-8"?>
    <FindGame>
      <Playlist id="MEDIUM" isMix="true" availableMixTags="brSlayer,snipers,fiestaFeatured,grifballFeatured" mpsdHopperName="Cascade8PTeamMix">
        <HopperEntry tag="brSlayer" map="_map_id_haloreach_countdown" />
        <HopperEntry tag="brSlayer" map="_map_id_halo3_guardian" />
        <HopperEntry tag="snipers" map="_map_id_halo3_guardian" />
        <HopperEntry tag="fiestaFeatured" secondary_tag="actionsack" map="_map_id_groundhog_lockout" />
        <HopperEntry tag="fiestaFeatured" secondary_tag="actionsack" map="_map_id_halo3_guardian" />
        <HopperEntry tag="fiestaFeatured" secondary_tag="actionsack" map="_map_id_halo3_construct" />
        <HopperEntry tag="grifballFeatured" map="_map_id_halo4_forge_island" />
        <!--<HopperEntry tag="grifballFeatured" map="_map_id_halo1_hangemhigh" />-->
        <HopperEntry tag="mayhemFeatured" map="_map_id_halo1_hangemhigh" />
      </Playlist>
      <Playlist id="MULTI" isMix="true" availableMixTags="rocketRaceFeatured" mpsdHopperName="Cascade8pTeamMix">
        <HopperEntry tag="rocketRaceFeatured" map="_map_id_halo3_sandtrap" />
      </Playlist>
      <Playlist id="RUMBLE" isMix="true" availableMixTags="brSlayer,fiestaFeatured" mpsdHopperName="Cascade8PFFAMix">
        <HopperEntry tag="brSlayer" map="_map_id_halo2_lockout" />
        <HopperEntry tag="fiestaFeatured" map="_map_id_halo2_lockout" />
      </Playlist>
      <Playlist id="H3Ranked" isRanked="true" mpsdHopperName="Cascade8PTeamRanked">
        <HopperEntry tag="brSlayer" map="_map_id_halo3_guardian" />
      </Playlist>
    </FindGame>
    """;
PlaylistSchedule.Week WeekAt(string utc) => PlaylistSchedule.Parse(ScheduleFile, DatabaseFile).At(DateTime.Parse(utc).ToUniversalTime());

await Check("schedule: the week's featured mode comes with the games that have maps for it, in every queue that has it", _ => Task.CompletedTask,
    _ => WeekAt("2026-12-30T19:00:00Z") is { Collection: "FiestaWeek" } week && week.Until == new DateTime(2027, 1, 6, 17, 0, 0, DateTimeKind.Utc)
      && week.For("Cascade8PTeamMix").Order().SequenceEqual(["Halo2A_fiestaFeatured", "Halo3_brSlayer", "Halo3_fiestaFeatured", "HaloReach_brSlayer"]) // snipers was taken out
      && week.For("Cascade8PFFAMix").Order().SequenceEqual(["Halo2_brSlayer", "Halo2_fiestaFeatured"]) && week.For("Cascade8PTeamRanked") is []);
await Check("schedule: last week's featured mode is gone at the weekly change, to the second", _ => Task.CompletedTask,
    _ => WeekAt("2026-12-23T16:59:59Z").For("Cascade8PTeamMix").Contains("Halo4_grifballFeatured") && !WeekAt("2026-12-23T17:00:00Z").For("Cascade8PTeamMix").Any(m => m.Contains("Featured"))
      && WeekAt("2026-12-30T16:59:59.5Z").Collection == "RaceWeek" && WeekAt("2026-12-30T17:00:00Z").Collection == "FiestaWeek");
await Check("schedule: Rocket Race's own playlist is not 4v4, though its queue name differs only in one letter's case", _ => Task.CompletedTask,
    _ => WeekAt("2026-12-24T00:00:00Z") is var week && week.For("Cascade8PTeamMix").Order().SequenceEqual(["Halo3_brSlayer", "Halo3_snipers", "HaloReach_brSlayer"])
      && week.For("Cascade8pTeamMix") is ["Halo3_rocketRaceFeatured"]);
await Check("schedule: outside every listed week the fallback collection counts, until the first week starts", _ => Task.CompletedTask,
    _ => WeekAt("2026-01-01T00:00:00Z") is { Collection: "Base" } early && early.Until == new DateTime(2026, 12, 16, 17, 0, 0, DateTimeKind.Utc)
      && WeekAt("2028-01-01T00:00:00Z") is { Collection: "Base" } late && late.Until == DateTime.MaxValue && late.For("Cascade8PTeamMix").Length == 3);
await Check("schedule: it replaces what MCC was seen searching, so a mode that rotated out is no longer offered", _ => Task.CompletedTask,
    w =>
    {
        w.Modes = ["Halo3_brSlayer", "Halo3_grifballFeatured"]; w.Learn(); // 8v8 in this fake MCC
        bool before = w.Queue.Options(Queue("8v8")).Contains("Halo3_grifballFeatured");
        var week = WeekAt("2026-12-30T19:00:00Z");
        w.Queue.OfferedNow = week.For;
        var four = w.Queue.Options(Queue("4v4"));
        return before && !w.Queue.Options(Queue("8v8")).Contains("Halo3_grifballFeatured") && w.Queue.Options(Queue("8v8")).Count == 37 // no 8v8 playlist in the cut-down file
            && four.Count == 50 && four.Take(48).All(m => !m.Contains("Featured")) && four.Skip(48).SequenceEqual(["Halo2A_fiestaFeatured", "Halo3_fiestaFeatured"])
            && w.Queue.Options(Queue("ffa"))[^1] == "Halo2_fiestaFeatured" && w.Queue.Options(Queue("h3-slayer")).Count == 0;
    });
await Check("a search from Firefight does not give 8v8 its input rules, one from 4v4 does",
    async w =>
    {
        w.Input = "HaveGamepad"; w.Learn();
        w.Input = "WantMouseAndKeyboard"; w.Queue.Select(["8v8"]);
        w.Search(hopper: "Cascade4PFFAMix"); await w.Until(() => w.Has8v8Search); w.MccCancels(); await w.Until(() => !w.Has8v8Search);
        w.Search(); await w.Until(() => w.Has8v8Search); w.MccCancels();
    },
    w => w.Posted.Where(p => p.Hopper == World.Eight).Select(p => (string)p.Attributes["AllowedInputDevices"]![0]!).ToArray() is ["HaveGamepad", "WantMouseAndKeyboard"]);
await Check("every queue offers what MCC's file lists",
    w => Task.CompletedTask,
    w => string.Join(" ", DualQueue.All.Where(q => !q.Ranked).Select(q => w.Queue.Options(q).Count)) == "6 20 48 37 41 4 7 9" && DualQueue.All.All(q => w.Queue.Options(q).Distinct().Count() == w.Queue.Options(q).Count));

// The alert says exactly what matched.
async Task<string> HeldMatch(World w, params string[][] seats)
{
    w.PlayerSwitches = false; w.MatchModes = seats; await Both(w); w.Match8v8("other");
    await w.Until(() => w.Queue.Held is { Match.Length: > 0 }); return w.Queue.Held?.Match ?? "";
}
await Check("the alert names the one mode every player accepted",
    async w => w.HeldMatch = await HeldMatch(w, ["Halo3_snipers", "Halo4_brSlayer"], ["Halo1_brSlayer", "Halo3_snipers"]),
    w => w.HeldMatch == "Halo 3: Snipers" && w.LoggedPart("cancel and search 8v8: Halo 3: Snipers."));
await Check("the alert lists every mode still possible",
    async w => w.HeldMatch = await HeldMatch(w, ["any"], []),
    w => w.HeldMatch == "Halo 3: BR Slayer, Snipers");
await Check("the match's mode cannot be read: the switch still works",
    async w => { w.MatchUnreadable = true; await Both(w); w.Match8v8("other"); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8);

// Ranked playlists, which share hoppers.
const string RankedFour = "Cascade8PTeamRanked", Slayer = "$MP_H3RankedTeamSlayer_Title", Hardcore = "$MP_H3TeamHardcore_Title";
await Check("ranked found while searching social: MCC is moved, with the real rank and no Toolbox notes",
    async w => { w.Modes = ["any"]; w.Rank = 25; w.Input = "WantGamepad"; w.Learn(hopper: RankedFour, title: Slayer); w.Modes = ["Halo3_brSlayer"]; w.Rank = 1; w.Input = "HaveGamepad";
        w.Queue.Select(["h3-slayer"]); w.Search(); await w.Until(() => w.HasToolboxSearch(RankedFour)); w.MatchIn(RankedFour); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && w.Posted is [{ Attributes: var a }] && (int)a["AverageGroupSkillLevel"]! == 25 && (string)a["AllowedInputDevices"]![0]! == "WantGamepad" &&
         !a.ContainsKey("ToolboxParty") && (string)a["GameMode"]! == $"1-{Slayer}-default-0-1_1" && DualQueue.ModesOf(a).Single() == "any");
await Check("held ranked Team Slayer is not given to a Hardcore search in the same hopper",
    async w => { w.SwitchTitle = Hardcore; w.Learn(hopper: RankedFour, title: Slayer); w.Queue.Select(["h3-slayer"]); w.Search(); await w.Until(() => w.HasToolboxSearch(RankedFour)); w.MatchIn(RankedFour);
        await w.Until(() => w.Asked && !w.SeatIn8v8); await w.Until(() => w.HasToolboxSearch(RankedFour)); w.MccCancels(); },
    w => !w.MccIn8v8);
await Check("searching ranked in MCC runs social beside it",
    async w => { w.Learn(); w.Queue.Select(["8v8"]); w.Search(hopper: RankedFour, title: Slayer); await w.Until(() => w.Has8v8Search); w.MatchIn(World.Eight); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && w.ToldQueue == World.Eight);
await Check("a solo rank is not used for a party",
    async w => { w.Learn(); w.Learn(hopper: RankedFour, title: Slayer); w.Queue.Select(["8v8", "h3-slayer"]); w.Search(2); await w.Until(() => w.Has8v8Search); w.Found = w.ToolboxHoppers; w.MccCancels(); },
    w => w.Found is [World.Eight] && w.LoggedPart("Not included: Ranked H3 Team Slayer"));
await Check("a party's rank is used for that party",
    async w => { w.Learn(hopper: RankedFour, title: Slayer, squad: 2); w.Queue.Select(["h3-slayer"]); w.Search(2); await w.Until(() => w.HasToolboxSearch(RankedFour)); w.StillSearching = true; w.MccCancels(); },
    w => w.StillSearching && !w.TimedOut);

// Automatic switch: the Toolbox presses MCC's menu keys. The fake menu does what MCC would do.
await Check("automatic: the menu switch gets the held match, and the player is not asked",
    async w => { w.UseMenu(); await Both(w); w.Match8v8("other"); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && !w.Asked && w.ToldQueue == World.Eight && w.MenuPath is { Queue: "8v8", Preset: "", Playlist: "" });
await Check("automatic: the overlay says hands off while pressing",
    async w => { w.UseMenu(); w.MenuDelay = 60; await Both(w); w.Match8v8("other"); await w.Until(() => w.Queue.Held is not null); w.StillSearching = w.Queue.Held is { Automatic: true }; await w.Until(() => w.MccIn8v8); },
    w => w.StillSearching && w.MccIn8v8);
await Check("automatic: the mode is shown while switching and while joining",
    async w => { w.UseMenu(); w.MenuDelay = 100; w.MatchModes = [["Halo3_snipers", "Halo4_brSlayer"], ["Halo1_brSlayer", "Halo3_snipers"]]; await Both(w); w.Match8v8("other");
        await w.Until(() => w.Queue.Held is { Automatic: true, Match: "Halo 3: Snipers" }); w.StillSearching = w.Queue.Held is { Automatic: true, Match: "Halo 3: Snipers" };
        await w.Until(() => w.Queue.Moving is not null); w.HeldMatch = w.Queue.Moving?.Match; await w.Until(() => w.MccIn8v8); },
    w => w.StillSearching && w.HeldMatch == "Halo 3: Snipers" && w.MccIn8v8 && w.LoggedPart("8v8 FOUND: Halo 3: Snipers. Switching MCC") && w.LoggedPart("is connecting: Halo 3: Snipers."));
await Check("automatic: names only chosen modes while they are being ticked, then what MCC really searched",
    async w => { w.UseMenu(); w.MenuDelay = 100; w.MatchModes = [["Halo3_snipers", "Halo4_bigteamheavies", "HaloReach_snipers"]]; await Both(w); w.Match8v8("other");
        await w.Until(() => w.Queue.Held is { Match.Length: > 0 }); w.HeldMatch = w.Queue.Held?.Match; w.StillSearching = w.MenuPath?.Tiles is not null; await w.Until(() => w.MccIn8v8); },
    w => w.StillSearching && w.HeldMatch == "Halo 3: Snipers");
await Check("automatic: no tiles are needed when the preset can only give a chosen mode",
    async w => { w.UseMenu(); w.MenuDelay = 100; w.MatchModes = [["Halo3_snipers"]]; await Both(w); w.Match8v8("other");
        await w.Until(() => w.Queue.Held is { Match.Length: > 0 }); w.StillSearching = await w.MenuPath!.Tiles!(default) is null; await w.Until(() => w.MccIn8v8); },
    w => w.StillSearching);
await Check("automatic: tiles are needed when the preset could give another mode",
    async w => { w.UseMenu(); w.MenuDelay = 100; w.MatchModes = [["Halo3_snipers", "Halo4_heavies"]]; await Both(w); w.Match8v8("other");
        await w.Until(() => w.Queue.Held is { Match.Length: > 0 }); w.StillSearching = await w.MenuPath!.Tiles!(default) == new MenuTicks(0b010000, 0b01000000); await w.Until(() => w.MccIn8v8); },
    w => w.StillSearching);
await Check("automatic: a failed step asks the player, who can still switch",
    async w => { w.UseMenu(problem: "MCC did not cancel its search"); w.PlayerSwitches = true; await Both(w); w.Match8v8("other"); await w.Until(() => w.MccIn8v8); },
    w => w.Asked && w.MccIn8v8 && w.LoggedPart("The menu switch stopped: MCC did not cancel its search"));
await Check("automatic: PLAY did nothing, so the player is asked and the seat given back",
    async w => { w.UseMenu(searches: false); await Both(w); w.Match8v8("other"); await w.Until(() => w.Queue.Status.Contains("given back")); },
    w => w.Asked && !w.MccIn8v8 && w.LoggedPart("did not start the new search"));
await Check("automatic: landing in the wrong queue does not use the held match",
    async w => { w.UseMenu(landsIn: World.Two); await Both(w); w.Match8v8("other"); await w.Until(() => w.LoggedPart("ended up in 2v2 instead of 8v8") && !w.SeatIn8v8); w.Found = [w.Queue.Held?.Queue ?? "none"]; w.MccCancels(); },
    w => !w.MccIn8v8 && !w.Asked && w.Found is ["none"]);
await Check("automatic: MCC's own match while the keys are pressed stops the presses",
    async w => { w.UseMenu(); w.MenuDelay = 5000; await Both(w); w.Match8v8("other"); await w.Until(() => w.Queue.Held is not null); w.Match4v4(); w.MccReads(); await w.Until(() => w.MenuStopped); },
    w => w.MccIn4v4 && !w.MccIn8v8 && w.MenuStopped && !w.Asked);
await Check("automatic: social to ranked goes to the playlist that matched",
    async w => { w.UseMenu(landsIn: RankedFour, title: Slayer); w.Learn(hopper: RankedFour, title: Slayer); w.Queue.Select(["h3-slayer"]); w.Search(); await w.Until(() => w.HasToolboxSearch(RankedFour));
        w.MatchIn(RankedFour); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && !w.Asked && w.MenuPath is { Playlist: "H3 Team Slayer" });
await Check("automatic: ranked to social",
    async w => { w.UseMenu(); w.Learn(); w.Queue.Select(["8v8"]); w.Search(hopper: RankedFour, title: Slayer); await w.Until(() => w.Has8v8Search); w.MatchIn(World.Eight); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && !w.Asked && w.MenuPath is { Queue: "8v8", Playlist: "" });
await Check("automatic: the wrong ranked playlist does not use the held match",
    async w => { w.UseMenu(landsIn: RankedFour, title: Hardcore); w.Learn(hopper: RankedFour, title: Slayer); w.Queue.Select(["h3-slayer"]); w.Search(); await w.Until(() => w.HasToolboxSearch(RankedFour));
        w.MatchIn(RankedFour); await w.Until(() => w.LoggedPart("ended up in Ranked H3 Team Hardcore instead of Ranked H3 Team Slayer")); w.MccCancels(); await w.Until(() => !w.SeatIn8v8); },
    w => !w.MccIn8v8 && !w.SeatIn8v8);
await Check("automatic: 1v1 goes through CUSTOM",
    async w => { w.UseMenu(landsIn: "Cascade2PTeamMix"); w.Learn(hopper: "Cascade2PTeamMix"); w.Queue.Select(["1v1"]); w.Search(); await w.Until(() => w.HasToolboxSearch("Cascade2PTeamMix")); w.MatchIn("Cascade2PTeamMix"); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && !w.Asked && w.MenuPath is { Queue: "1v1", Custom: true });
// Going back after a failed connection: MCC searches the queue it was moved to by itself, and is walked back to where it was.
async Task FailedSwitch(World w) { w.UseMenu(); await Both(w); w.Match8v8("other"); await w.Until(() => w.Queue.Status.Contains("connecting")); w.MccLeaves8v8(); }
await Check("automatic: after a failed connection MCC is taken back to its queue, with its modes ticked",
    async w => { await FailedSwitch(w); w.Search(hopper: World.Eight); await w.Until(() => w.LoggedPart("MCC is back in 4v4") && w.HasToolboxSearch(World.Eight)); w.MccCancels(); },
    w => w.MenuPaths.Count == 2 && w.MenuPaths[1] is { Queue: "4v4", Preset: "ANY", Tiles: not null } && w.LoggedPart("Menu switch back from 8v8 to 4v4, ticking the 2 modes")
      && w.LoggedPart("Taking MCC back to 4v4") && !w.LoggedPart("Searching 8v8 and"));
await Check("automatic: the walk back stops: the player is told, nothing else is pressed",
    async w => { w.ReturnProblem = "MCC did not cancel its search"; await FailedSwitch(w); w.Search(hopper: World.Eight); await w.Until(() => w.Queue.Status.Contains("Could not take MCC back")); w.MccCancels(); },
    w => w.MenuPaths.Count == 2 && w.Queue.Status.Contains("Could not take MCC back to 4v4: MCC did not cancel its search"));
await Check("automatic: the player goes back by hand first: nothing is pressed",
    async w => { await FailedSwitch(w); w.Search(); await w.Until(() => w.Has8v8Search); w.MccCancels(); },
    w => w.MenuPaths.Count == 1 && w.LoggedPart("MCC is searching 4v4 again, so it is not walked back"));
await Check("automatic: MCC searches again too late: it is left where it is",
    async w => { await FailedSwitch(w); await Task.Delay(250); w.Search(hopper: World.Eight); await w.Until(() => w.LoggedPart("came too late")); w.MccCancels(); },
    w => w.MenuPaths.Count == 1, returnWait: TimeSpan.FromMilliseconds(100));
await Check("automatic: turned off after a failed connection: nothing is pressed",
    async w => { await FailedSwitch(w); w.Queue.SetEnabled(false); w.Search(hopper: World.Eight); await Task.Delay(100); },
    w => w.MenuPaths.Count == 1);
await Check("return: a preset that ticks every searched mode needs no tiles; 1v1 always ticks", _ => Task.CompletedTask,
    w => w.Queue.ReturnPath(Queue("8v8"), [.. w.Queue.Options(Queue("8v8"))], out _).Tiles is null
      && w.Queue.ReturnPath(Queue("8v8"), ["Halo3_snipers"], out _).Tiles is not null
      && w.Queue.ReturnPath(Queue("1v1"), [.. w.Queue.Options(Queue("1v1"))], out _) is { Custom: true, Tiles: not null }
      && w.Queue.ReturnPath(Queue("h3-slayer"), ["any"], out _).Tiles is null);
// Going back after a game: MCC stays on the queue it was moved to and does not search by itself.
async Task PlayedSwitch(World w) { w.UseMenu(); await Both(w); w.Match8v8("other"); await w.Until(() => w.Queue.Status.Contains("connecting")); await Task.Delay(400); }
await Check("after a game: MCC is taken back to its queue and no search is started",
    async w => { await PlayedSwitch(w); w.MccLeaves8v8(); await w.Until(() => w.Queue.Status.StartsWith("MCC is back on 4v4")); },
    w => w.MenuPaths.Count == 2 && w.MenuPaths[1] is { AfterGame: true, Queue: "4v4", Preset: "ANY" } && w.LoggedPart("Game over. Taking MCC back to 4v4")
      && w.LoggedPart("Menu switch back after the game, from 8v8 to 4v4") && w.Queue.ReturningTo is null && !w.Has8v8Search);
await Check("history: a found match is listed with its queue, modes, server and how it ended",
    async w => { await PlayedSwitch(w); w.Leads.Add(w.Queue.History is [{ Queue: "8v8", Result: "Joined", Server: "", Modes.Length: > 0 }]);
        w.Queue.ObserveServer("East US"); w.Leads.Add(w.Queue.History[0].Server == "East US"); w.MccLeaves8v8();
        await w.Until(() => w.Queue.Status.StartsWith("MCC is back on 4v4")); w.Queue.ObserveServer("West US"); },
    w => w.Leads is [true, true] && w.Queue.History is [{ Queue: "8v8", Server: "East US" } row] && row.Result.StartsWith("In the match for 0:0"));
await Check("history: a match MCC could not connect to says so",
    async w => { w.UseMenu(); await Both(w); w.Match8v8("other"); await w.Until(() => w.Queue.Status.Contains("connecting")); w.MccLeaves8v8(); await Task.Delay(50); },
    w => w.Queue.History is [{ Queue: "8v8", Result: "Could not connect" or "The host left before the game" }]);
await Check("after a game: the overlay knows a game is on, and that MCC is being taken back",
    async w => { await PlayedSwitch(w); w.Leads.Add(w.Queue.Playing); w.MenuDelay = 300; w.MccLeaves8v8(); w.Leads.Add(!w.Queue.Playing);
        await w.Until(() => w.MenuPaths.Count == 2); w.Leads.Add(w.Queue.ReturningTo == "4v4"); await w.Until(() => w.Queue.ReturningTo is null); },
    w => w.Leads.Count == 3 && w.Leads.All(x => x));
await Check("after a game: the first seconds in a match are the lobby, not the game",
    async w => { await Both(w); w.Match4v4(); w.MccReads(); w.Leads.Add(!w.Queue.Playing); await Task.Delay(250); w.Leads.Add(w.Queue.Playing); w.Search(); w.Leads.Add(!w.Queue.Playing); await w.Until(() => w.Has8v8Search); w.MccCancels(); },
    w => w.Leads.Count == 3 && w.Leads.All(x => x));
await Check("after a game: the player searching first stops the walk, and Multi Queue carries on",
    async w => { await PlayedSwitch(w); w.MenuDelay = 5000; w.MccLeaves8v8(); await w.Until(() => w.MenuPaths.Count == 2); w.Search(); await w.Until(() => w.MenuStopped && w.Has8v8Search); w.MccCancels(); },
    w => w.MenuStopped && w.LoggedPart("so the walk back to 4v4 after the game stopped") && !w.Queue.Status.StartsWith("MCC is back"));
await Check("after a late lobby break-up MCC searches by itself at once: no game was played, so it is taken back to its queue",
    async w => { await PlayedSwitch(w); w.MenuDelay = 5000; w.MccLeaves8v8(); await w.Until(() => w.MenuPaths.Count == 2); w.MenuDelay = 0; w.Search(hopper: World.Eight);
        await w.Until(() => w.LoggedPart("MCC is back in 4v4") && w.HasToolboxSearch(World.Eight)); w.MccCancels(); },
    w => w.MenuStopped && w.MenuPaths.Count == 3 && w.MenuPaths[2] is { AfterGame: false, CancelOnly: false, Queue: "4v4" } && w.LoggedPart("so that match never started. Taking MCC back to 4v4"));
await Check("after a game: the walk fails, the player is told",
    async w => { await PlayedSwitch(w); w.ReturnProblem = "MCC's menu did not show after the game"; w.MccLeaves8v8(); await w.Until(() => w.Queue.Status.StartsWith("Could not take MCC back")); },
    w => w.Queue.Status == "Could not take MCC back to 4v4: MCC's menu did not show after the game. Pick it in MCC yourself.");
await Check("after a game MCC found itself: nothing is pressed",
    async w => { w.UseMenu(); await Both(w); w.Match4v4(); w.MccReads(); await Task.Delay(400); w.MccLeaves("m4"); await Task.Delay(100); },
    w => w.MenuPaths.Count == 0);
await Check("after a game: the party changed, so MCC is left where it is",
    async w => { await PlayedSwitch(w); w.SquadPut("s1"); w.SquadRead("s1", "me", "me", "friend0"); w.MccLeaves8v8(); await Task.Delay(100); },
    w => w.MenuPaths.Count == 1 && w.LoggedPart("Not taking MCC back to 4v4 after the game: the party changed"));
await Check("after a game, switched off: nothing is pressed",
    async w => { await PlayedSwitch(w); w.Queue.SetEnabled(false); w.MccLeaves8v8(); await Task.Delay(100); },
    w => w.MenuPaths.Count == 1);await Check("switched off: the menu is never touched",
    async w => { w.UseMenu(); w.Queue.AutoSwitch = false; w.PlayerSwitches = true; await Both(w); w.Match8v8("other"); await w.Until(() => w.MccIn8v8); },
    w => w.Asked && w.MenuPath is null);

await Check("menu: every ranked queue has its on-screen name, and it is read back exactly", _ => Task.CompletedTask,
    _ => DualQueue.All.Where(q => q.Ranked).All(q => MenuPlace.From(MenuPage.Competitive, DualQueue.PathTo(q)!.Playlist).Row == DualQueue.PathTo(q)!.Playlist) && DualQueue.PathTo(Queue("invasion"))!.Playlist == "Halo: Reach Invasion");
await Check("menu: a slightly misread row is recognised, a doubtful one is not", _ => Task.CompletedTask,
    _ => MenuPlace.From(MenuPage.Competitive, "H3 Tearn Slayer").Row == "H3 Team Slayer" && MenuPlace.From(MenuPage.Competitive, "H2 Team Hardcore").Row == "" && MenuPlace.From(MenuPage.Social, "PIAY").Row == "PLAY"
      && MenuPlace.From(MenuPage.Social, "").Row == "" && MenuPlace.PageOf("SOCIAL GAMES") == MenuPage.Social && MenuPlace.PageOf("COMPETITIVE GAMES") == MenuPage.Competitive && MenuPlace.PageOf("FIREFIGHT") == MenuPage.Unknown);

// The player's choices on the tab.
const string OldFile = """{"Queues":["4v4","firefight2","h3-slayer"],"Modes":{"4v4":["Halo3_brSlayer"]}}""";
MultiQueueOptions Reload(MultiQueueOptions options) => new(options.ToJson());
string InUse(MultiQueueOptions options) => string.Join(" ", options.InUse.Order(StringComparer.Ordinal));
DualQueue.SocialQueue Pick(string key) => DualQueue.All.Single(q => q.Key == key);
await Check("options: choices from before the presets go into all of them", _ => Task.CompletedTask,
    _ => { var o = Reload(new(OldFile)); bool Same() => InUse(o) == "4v4 firefight2 h3-slayer" && o.Modes(Pick("4v4"))!.Single() == "Halo3_brSlayer" && o.Modes(Pick("8v8")) is null;
        bool first = Same(); foreach (string key in (string[])["ranked", "social", "4v4"]) o.Turn(key, 1); return first && Same() && o.Showing("4v4") == 1; });
await Check("options: a change stays in its own preset and is saved", _ => Task.CompletedTask,
    _ => { var o = new MultiQueueOptions(OldFile); o.Turn("social", 1); o.Tick(Pick("8v8"), true); o.Tick(Pick("4v4"), false); o.Turn("4v4", -1); o.SetModes(Pick("4v4"), ["Halo1_snipers"]);
        o = Reload(o); bool second = InUse(o) == "8v8 firefight2 h3-slayer" && o.Modes(Pick("4v4"))!.Single() == "Halo1_snipers" && o.Showing("4v4") == 2;
        o.Turn("social", -1); o.Turn("4v4", 1); return second && InUse(o) == "4v4 firefight2 h3-slayer" && o.Modes(Pick("4v4"))!.Single() == "Halo3_brSlayer"; });
await Check("options: a section that is off is not searched but keeps its ticks", _ => Task.CompletedTask,
    _ => { var o = new MultiQueueOptions(OldFile); o.SetOn("ranked", false); o = Reload(o); bool off = InUse(o) == "4v4 firefight2" && !o.IsOn("ranked") && !o.IsOpen("ranked") && o.Ticked("ranked").Contains("h3-slayer");
        o.SetOn("ranked", true); return off && o.IsOpen("ranked") && InUse(o) == "4v4 firefight2 h3-slayer"; });
await Check("options: presets are renamed, saved as new and deleted", _ => Task.CompletedTask,
    _ => { var o = new MultiQueueOptions(OldFile); o.Rename("social", "  Fast  "); o.Add("social"); bool copied = o.Showing("social") == 3 && InUse(o) == "4v4 firefight2 h3-slayer" && o.NameOf("social") == "PRESET 4";
        o.Rename("social", "Big"); o.Tick(Pick("8v8"), true); o = Reload(o); bool kept = o.NameOf("social") == "Big" && o.Ticked("social").Count == 2;
        o.Turn("social", 1); bool apart = o.NameOf("social") == "Fast" && o.Ticked("social").Count == 1; o.Rename("social", " "); bool reset = o.NameOf("social") == "PRESET 1";
        o.Turn("social", -1); o.Remove("social"); o = Reload(o); bool gone = o.Count("social") == 3 && o.Showing("social") == 2 && o.NameOf("social") == "PRESET 3";
        while (o.Remove("social")) { } bool one = o.Count("social") == 1 && InUse(o).StartsWith("4v4"); while (o.Add("social")) { }
        return copied && kept && apart && reset && gone && one && o.Count("social") == MultiQueueOptions.MaxPresets && Reload(o).Count("social") == MultiQueueOptions.MaxPresets; });
await Check("options: a file from when search again after a game was a tick is still read", _ => Task.CompletedTask,
    _ => InUse(new MultiQueueOptions(OldFile.Replace("{\"Queues\"", "{\"SearchAgain\":true,\"Queues\""))) == "4v4 firefight2 h3-slayer");
await Check("options: an older version still reads the file", _ => Task.CompletedTask,
    _ => { var o = new MultiQueueOptions(OldFile); o.SetOn("ranked", false); var file = JsonNode.Parse(o.ToJson())!; return file["Queues"]!.AsArray().Count == 2 && (string)file["Modes"]!["4v4"]![0]! == "Halo3_brSlayer"; });
await Check("options: the match found sound's volume and mute are saved, and an older file plays at full volume", _ => Task.CompletedTask,
    _ => { var o = new MultiQueueOptions(OldFile); bool first = o.Volume == 100 && !o.Muted && o.SoundLevel == 100; o.Volume = 35; o.Muted = true; o = Reload(o);
        bool kept = o.Volume == 35 && o.Muted && o.SoundLevel == 0 && InUse(o) == "4v4 firefight2 h3-slayer"; o.Muted = false; o.Volume = 400; bool top = o.SoundLevel == 100; o.Volume = -5;
        return first && kept && top && o.Volume == 0 && new MultiQueueOptions("""{"Volume":900}""").Volume == 100; });
await Check("sound: a playable file whose loudness follows the volume", _ => Task.CompletedTask,
    _ => { int Peak(int v) { var w = MatchSound.Wav(v); int peak = 0; for (int i = 44; i < w.Length; i += 2) peak = Math.Max(peak, Math.Abs((int)BitConverter.ToInt16(w, i))); return peak; }
        var wav = MatchSound.Wav(100); bool header = System.Text.Encoding.ASCII.GetString(wav, 0, 4) == "RIFF" && BitConverter.ToInt32(wav, 4) == wav.Length - 8 && BitConverter.ToInt32(wav, 40) == wav.Length - 44;
        return header && Peak(0) == 0 && Peak(100) is > 28000 and < 32767 && Peak(50) < Peak(100) / 2 && Peak(50) > 0 && Peak(10) > 0 && Peak(500) == Peak(100); });
await Check("options: a damaged file or a first start gives the defaults", _ => Task.CompletedTask,
    _ => new[] { null, "{", "null", "[]", """{"Showing":{"social":9,"x":1},"Off":["y"]}""" }.All(j => InUse(new(j)) == "4v4 8v8") && InUse(new(null, ["2v2"])) == "2v2");

// The real menu walk on a simulated MCC.
async Task Walk(string name, string to, FakeMenu menu, Func<FakeMenu, string?, bool> expect) => await Check("walk: " + name,
    async _ => { var path = DualQueue.PathTo(Queue(to)); if (menu.Wanted is { } tiles) path = path with { Tiles = _ => Task.FromResult<MenuTicks?>(tiles) };
        if (menu.Party) path = path with { Party = true, PartyHere = () => menu.FriendsBackAfter == int.MaxValue ? false : --menu.FriendsBackAfter < 0 };
        menu.Result = await new MccMenuWalk(menu, _ => { }) { Pace = menu.Pace }.RunAsync(path, menu.Stopped.Task, default); }, _ => expect(menu, menu.Result));
static bool Searched(FakeMenu menu, string what) => menu.Result is null && menu.Searches is [var only] && only == what;
// In a party.
await Walk("party: asked to bring the party, YES first", "h3-slayer", new(MenuPage.Social) { Party = true, Asks = true, OnYes = true }, (m, _) => Searched(m, "H3 Team Slayer") && m.Brought && !m.LeftBehind);
await Walk("party: asked to bring the party, NO first", "4v4", new(MenuPage.Competitive) { Party = true, Asks = true, Playlist = 2 }, (m, _) => Searched(m, "ANY") && m.Brought && !m.LeftBehind);
await Walk("party: YES cannot be told apart, so Enter is never pressed", "h3-slayer", new(MenuPage.Social) { Party = true, Asks = true, ButtonsReadable = false }, (m, r) => r!.StartsWith("YES could not be chosen") && !m.Pressed.Contains(MenuKey.Enter));
await Walk("party: YES cannot be reached", "h3-slayer", new(MenuPage.Social) { Party = true, Asks = true, ButtonsMove = false }, (m, r) => r!.StartsWith("YES could not be chosen") && !m.Pressed.Contains(MenuKey.Enter));
await Walk("party: waits until the friends are back before searching", "h3-slayer", new(MenuPage.Social) { Party = true, Asks = true, FriendsBackAfter = 8 }, (m, _) => Searched(m, "H3 Team Slayer") && m.FriendsBackAfter < 0);
await Walk("party: friends that do not come back are not left behind", "h3-slayer", new(MenuPage.Social) { Party = true, Asks = true, FriendsBackAfter = int.MaxValue }, (m, r) => r == "the party was not back together" && m.Searches.Count == 0);
await Walk("party: an idle friend, tried again until it works", "8v8", new(MenuPage.Social) { Party = true, IdleFor = 2 }, (m, _) => Searched(m, "BIG TEAM BATTLE") && m.IdleFor == 0);
await Walk("party: an idle friend in a ranked search", "h3-slayer", new(MenuPage.Social) { Party = true, IdleFor = 1 }, (m, _) => Searched(m, "H3 Team Slayer"));
await Walk("party: not the leader", "h3-slayer", new(MenuPage.Social) { Party = true, Refuses = true }, (m, r) => r == "you are not the party leader" && m.Searches.Count == 0);
await Walk("party: MCC asks before anything is pressed, over the search", "8v8", new(MenuPage.Social) { Party = true, AsksFirst = true, OnYes = true },
    (m, _) => Searched(m, "BIG TEAM BATTLE") && m.Brought && m.Pressed[0] == MenuKey.Enter);
await Walk("party: asked first with NO highlighted, YES is chosen before Enter", "h3-slayer", new(MenuPage.Social) { Party = true, AsksFirst = true },
    (m, _) => Searched(m, "H3 Team Slayer") && m.Brought && !m.LeftBehind);
await Walk("party: no questions asked, same queue type", "8v8", new(MenuPage.Social) { Party = true }, (m, _) => Searched(m, "BIG TEAM BATTLE") && !m.Brought);
foreach (var (what, menu, keys) in new (string, FakeMenu, MenuKey[])[] {
    ("only cancels the search, nothing else is pressed", new(MenuPage.Social), [MenuKey.Escape]),
    ("in a party, MCC's question is answered first", new(MenuPage.Social) { Party = true, AsksFirst = true, OnYes = true }, [MenuKey.Enter, MenuKey.Escape]) })
    await Check("walk: back to the menu " + what,
        async _ => menu.Result = await new MccMenuWalk(menu, _ => { }) { Pace = menu.Pace }.RunAsync(DualQueue.PathTo(Queue("8v8")) with { CancelOnly = true, Party = menu.Party }, menu.Stopped.Task, default),
        _ => menu.Result is null && menu.Pressed.SequenceEqual(keys) && menu.Searches.Count == 0);
await Walk("the player list is open", "8v8", new(MenuPage.Social) { Roster = true }, (m, _) => Searched(m, "BIG TEAM BATTLE") && m.Pressed.Take(3).Count(k => k == MenuKey.Escape) == 2);
await Walk("the player list is open but not recognised", "8v8", new(MenuPage.Social) { Roster = true, RosterSeen = false }, (m, _) => Searched(m, "BIG TEAM BATTLE"));
await Check("popup: MCC's texts and the highlighted button", _ => Task.CompletedTask, _ =>
{
    const string Ask = "BRING GAME SESSION WITH YOU? You have decided to switch lobbies. Do you want to bring the members of your current game session with you to the new lobby? YES NO";
    MenuPopup Read(params MenuPopup.Button[] buttons) => MenuPopup.From(Ask, buttons);
    return MenuPopup.KindOf("You are about to leave the lobby, do you want to bring members of your game session with you?") == PopupKind.BringParty
        && MenuPopup.KindOf("WARNING: You are unable to enter matchmaking with idling players. OK") == PopupKind.Idling && MenuPopup.KindOf("CANCEL MATCHMAKING? Are you sure you want to cancel matchmaking?") == PopupKind.None
        && MenuPopup.KindOf("NOT PARTY LEADER") == PopupKind.NotLeader && Read() == new MenuPopup(PopupKind.BringParty) && Read(new MenuPopup.Button("YES", 10, 10, 90)).OnYes == false
        && Read(new("YES", 10, 10, 90), new("NO", 80, 10, 40)).OnYes && Read(new("YES", 10, 10, 40), new("NO", 80, 10, 90)).ToYes == MenuKey.Left && Read(new("YES", 10, 10, 40), new("NO", 10, 60, 41)).ToYes == MenuKey.Up
        && !Read(new("YES", 10, 10, 44), new("NO", 10, 60, 40), new("CANCEL", 10, 110, 90)).OnYes;
});
await Check("party: the squad's host decides who leads", async w => { w.Queue.Select(["8v8"]); w.Queue.SetEnabled(true); w.SquadPut("s1"); w.SquadRead("s1", "me", "me"); w.Leads.Add(!w.Queue.NotLeader);
    w.SquadPut("s2"); w.SquadRead("s2", "friend0", "me", "friend0"); w.Leads.Add(w.Queue.NotLeader && w.Queue.Status.StartsWith("Waiting: you are not the party leader"));
    w.SquadRead("s3", "other", "other", "someone"); w.Leads.Add(w.Queue.NotLeader); // a squad without this player says nothing
    w.SquadRead("s2", "me", "me", "friend0"); w.Leads.Add(!w.Queue.NotLeader && !w.Queue.Status.StartsWith("Waiting")); await Task.CompletedTask; }, w => w.Leads.Count == 4 && w.Leads.All(x => x));
await Check("party: the menu switch is told about the party and who is missing", async w => { w.UseMenu(); w.MenuDelay = 60; w.Learn(squad: 2); w.Queue.Select(["8v8"]); w.SquadPut("s1"); w.SquadRead("s1", "me", "me", "friend0"); w.Search(squad: 2);
    await w.Until(() => w.Has8v8Search); w.MatchIn(World.Eight); await w.Until(() => w.MenuPath is not null); w.Leads.Add(w.MenuPath is { Party: true } && w.MenuPath.PartyHere!()); w.SquadPut("s2"); w.Leads.Add(!w.MenuPath!.PartyHere!());
    w.SquadRead("s2", "me", "me", "friend0"); w.Leads.Add(w.MenuPath!.PartyHere!()); }, w => w.Leads.Count == 3 && w.Leads.All(x => x));
await Walk("infection on CUSTOM to 4v4 finds ANY, not GRIFBALL", "4v4", new(MenuPage.Social), (m, _) => Searched(m, "ANY"));
await Walk("social to 8v8", "8v8", new(MenuPage.Social), (m, _) => Searched(m, "BIG TEAM BATTLE"));
await Walk("social to 2-player firefight", "firefight2", new(MenuPage.Social), (m, _) => Searched(m, "FIREFIGHT DOUBLES"));
await Walk("social to ranked", "hce-doubles", new(MenuPage.Social), (m, _) => Searched(m, "HCE Hardcore Doubles"));
await Walk("ranked to social", "4v4", new(MenuPage.Competitive) { Playlist = 2 }, (m, _) => Searched(m, "ANY"));
await Walk("ranked to social with the right preset already there", "infection", new(MenuPage.Competitive) { Preset = 8 }, (m, _) => Searched(m, "INFECTION") && !m.Pressed.Contains(MenuKey.Right) && !m.Pressed.Contains(MenuKey.Left));
await Walk("ranked to another ranked playlist", "h3-slayer", new(MenuPage.Competitive) { Playlist = 5 }, (m, _) => Searched(m, "H3 Team Slayer") && m.Pressed.Count(k => k == MenuKey.Escape) == 1);
await Walk("lists that stop at the end, with playlists in another order", "invasion", new(MenuPage.Competitive) { Playlist = 1, Wraps = false, Playlists = ["Halo: Reach Invasion", "H2A Team Hardcore", "H3 Team Slayer"] }, (m, _) => Searched(m, "Halo: Reach Invasion"));
await Walk("MCC returns to the Multiplayer menu after the cancel", "h4-squad", new(MenuPage.Multiplayer), (m, _) => Searched(m, "H4 Squad Battle"));
await Walk("every third look is unreadable", "h3-doubles", new(MenuPage.Social) { BlindEvery = 3 }, (m, _) => Searched(m, "H3 Team Doubles"));
await Walk("every fifth press is lost", "8v8", new(MenuPage.Competitive) { LoseEvery = 5, Playlist = 3 }, (m, _) => Searched(m, "BIG TEAM BATTLE"));
await Walk("a playlist that is not in MCC now starts nothing", "h2c-hardcore", new(MenuPage.Social), (m, r) => r == "H2C Team Hardcore was not found in the Competitive menu" && m.Searches.Count == 0);
await Walk("no preset with that size starts nothing", "ffa", new(MenuPage.Social) { Presets = [("ANY", "4v4"), ("CUSTOM", "infection")], Preset = 1 }, (m, r) => r == "the right GAME PRESET was not found" && m.Searches.Count == 0);
await Walk("MCC asks before cancelling: nothing more is pressed", "8v8", new(MenuPage.Social) { Cancels = false }, (m, r) => r == "MCC did not cancel its search" && m.Pressed.Count == 1);
MenuTicks Tiles(string queue, string chosen, string accepted = "") => MenuTicks.For(new World().Queue.Options(Queue(queue)), chosen.Split(' '), accepted.Split(' ', StringSplitOptions.RemoveEmptyEntries))!.Value.Tiles;
const string H3One = "Halo3_brSlayer", BigGuns = "HaloReach_firefightSmallBigGuns12 HaloReach_firefightSmallSnipers12";
await Check("tiles: positions follow MCC's order", _ => Task.CompletedTask,
    _ => Tiles("1v1", H3One) == new MenuTicks(0b10000, 1) && Tiles("firefight2", BigGuns) == new MenuTicks(0b01, 0b0110) && Tiles("8v8", "Halo4_heavies") == new MenuTicks(0b100000, 0b10000000)
      && Tiles("4v4", "Halo2A_snipers") == new MenuTicks(0b001000, 0b10000000) && Tiles("infection", "Halo4_infection") == new MenuTicks(0b1000, 1));
await Check("tiles: never allow a mode that was not chosen", _ => Task.CompletedTask,
    _ => { var some = MenuTicks.For(new World().Queue.Options(Queue("4v4")), ["Halo3_brSlayer", "HaloReach_snipers", "HaloReach_brSlayer"], [])!.Value; // Halo 3 snipers was not chosen
        return some.Modes.Order().SequenceEqual(["Halo3_brSlayer", "HaloReach_brSlayer"]) || some.Modes.Order().SequenceEqual(["HaloReach_brSlayer", "HaloReach_snipers"]); });
await Check("tiles: a mode the other players refuse does not matter", _ => Task.CompletedTask,
    _ => MenuTicks.For(new World().Queue.Options(Queue("4v4")), ["Halo3_brSlayer", "HaloReach_snipers"], ["Halo3_brSlayer", "HaloReach_snipers"])!.Value.Modes.Length == 2);
await Walk("infection on CUSTOM to 1v1", "1v1", new(MenuPage.Social) { Wanted = Tiles("1v1", H3One) }, (m, _) => Searched(m, "CUSTOM 1v1") && m.Ticks == m.Wanted);
await Walk("ANY to 1v1", "1v1", new(MenuPage.Social) { Preset = 0, Wanted = new(0b111111, 1) }, (m, _) => Searched(m, "CUSTOM 1v1") && m.Ticks == m.Wanted);
await Walk("ranked to 1v1, with lists that stop at the end and lost presses", "1v1", new(MenuPage.Competitive) { Playlist = 2, Wraps = false, LoseEvery = 5, Wanted = Tiles("1v1", H3One) }, (m, _) => Searched(m, "CUSTOM 1v1") && m.Ticks == m.Wanted);
await Walk("1v1 already set up in CUSTOM", "1v1", new(MenuPage.Social) { CustomSize = 0, Ticks = new(0b10000, 1), Wanted = Tiles("1v1", H3One) }, (m, _) => Searched(m, "CUSTOM 1v1") && m.Pressed.Count(k => k == MenuKey.Enter) == 1);
await Walk("1v1 when no tile fits starts nothing", "1v1", new(MenuPage.Social), (m, r) => r == "no ticked mode fits this match" && m.Searches.Count == 0);
await Walk("1v1 with every third look unreadable", "1v1", new(MenuPage.Social) { BlindEvery = 3, Wanted = Tiles("1v1", H3One) }, (m, _) => Searched(m, "CUSTOM 1v1") && m.Ticks == m.Wanted);
await Walk("firefight with only the chosen modes", "firefight2", new(MenuPage.Competitive) { Wanted = Tiles("firefight2", BigGuns) }, (m, _) => Searched(m, "CUSTOM firefight2") && m.Ticks == m.Wanted);
await Walk("wrong ticks left over from last time are put right", "firefight2", new(MenuPage.Social) { CustomSize = 6, Ticks = new(0b10, 0b1001), Wanted = Tiles("firefight2", BigGuns) }, (m, _) => Searched(m, "CUSTOM firefight2") && m.Ticks == m.Wanted);
await Walk("Down goes to the first tile of a row, not straight down", "4v4", new(MenuPage.Social) { DownGoesFirst = true, Wanted = Tiles("4v4", "Halo4_snipers") }, (m, _) => Searched(m, "CUSTOM 4v4") && m.Ticks == m.Wanted);
await Walk("if Enter does not tick, the preset is used", "8v8", new(MenuPage.Social) { EnterTicks = false, Wanted = Tiles("8v8", H3One) }, (m, _) => Searched(m, "BIG TEAM BATTLE"));
await Walk("if Enter does not tick, 1v1 starts nothing", "1v1", new(MenuPage.Social) { EnterTicks = false, Wanted = Tiles("1v1", H3One) }, (m, r) => r == "Enter did not change the tick of one tile" && m.Searches.Count == 0);
await Walk("the tiles cannot be reached: Enter is never pressed on a row above them", "1v1", new(MenuPage.Social) { TilesReachable = false, Wanted = Tiles("1v1", H3One) }, (m, r) => r == "the tiles could not be reached" && m.Searches.Count == 0);
await Walk("a highlighted row whose text cannot be read is never taken for a tile", "1v1", new(MenuPage.Social) { TilesReachable = false, HideRowText = true, Wanted = Tiles("1v1", H3One) }, (m, r) => r is not null && m.Searches.Count == 0 && !m.Pressed.Contains(MenuKey.Enter));
await Walk("a leftover CUSTOM is not taken for the real preset", "infection", new(MenuPage.Social), (m, _) => Searched(m, "INFECTION"));
await Walk("MCC loses focus halfway", "h3-slayer", new(MenuPage.Social) { FocusFor = 4 }, (m, r) => r == "MCC was no longer in front" && m.Searches.Count == 0);

async Task WalkBack(string name, string to, FakeMenu menu, Func<FakeMenu, string?, bool> expect) => await Check("walk after a game: " + name,
    async world => { menu.Idle = true; var path = world.Queue.ReturnPath(Queue(to), [], out _) with { AfterGame = true };
        menu.Result = await new MccMenuWalk(menu, _ => { }) { Pace = menu.Pace }.RunAsync(path, Task.CompletedTask, default); }, _ => expect(menu, menu.Result));
await WalkBack("waits out the scoreboard, then highlights the ranked playlist", "h3-slayer", new(MenuPage.Social) { Scoreboard = 20 },
    (m, r) => r is null && m.Searches.Count == 0 && m.Page == MenuPage.Competitive && m.Highlighted == "H3 Team Slayer");
await WalkBack("ranked to a social preset, stopping on PLAY", "4v4", new(MenuPage.Competitive) { Playlist = 2, Scoreboard = 5 },
    (m, r) => r is null && m.Searches.Count == 0 && m.Page == MenuPage.Social && m.Highlighted == "PLAY" && m.PresetName == "ANY");
await WalkBack("already on the right preset: only PLAY is highlighted", "infection", new(MenuPage.Social) { Preset = 8 },
    (m, r) => r is null && m.Searches.Count == 0 && m.Highlighted == "PLAY" && !m.Pressed.Contains(MenuKey.Left) && !m.Pressed.Contains(MenuKey.Right) && !m.Pressed.Contains(MenuKey.Escape));
await WalkBack("Back goes to the main menu: Multiplayer is opened from there", "h3-slayer", new(MenuPage.Social) { BackToMain = true, Scoreboard = 3 },
    (m, r) => r is null && m.Searches.Count == 0 && m.Page == MenuPage.Competitive && m.Highlighted == "H3 Team Slayer");
await WalkBack("main menu, from Competitive to a social preset", "4v4", new(MenuPage.Competitive) { BackToMain = true, Playlist = 3 },
    (m, r) => r is null && m.Searches.Count == 0 && m.Highlighted == "PLAY" && m.PresetName == "ANY");
await WalkBack("main menu with lists that stop at the end and lost presses", "invasion", new(MenuPage.Social) { BackToMain = true, Wraps = false, LoseEvery = 4 },
    (m, r) => r is null && m.Searches.Count == 0 && m.Highlighted == "Halo: Reach Invasion");
await Walk("a search: Back after the cancel still goes to Multiplayer", "h3-slayer", new(MenuPage.Social), (m, _) => Searched(m, "H3 Team Slayer"));
await Check("menu: the main menu is known by its rows, nothing else is taken for it", _ => Task.CompletedTask,
    _ => MenuPlace.MainFrom("MULTIPLAYER")?.Row == "MULTIPLAYER" && MenuPlace.MainFrom("MULTIPLAVER")?.Row == "MULTIPLAYER" && MenuPlace.MainFrom("QUIT TO DESKTOP")?.Page == MenuPage.Main
      && MenuPlace.MainFrom("PLAY") is null && MenuPlace.MainFrom("SOCIAL GAMES") is null && MenuPlace.MainFrom("") is null);
await WalkBack("party: asked before the menu shows", "h3-slayer", new(MenuPage.Social) { AsksFirst = true, OnYes = true, Scoreboard = 2 },
    (m, r) => r is null && m.Brought && m.Searches.Count == 0 && m.Highlighted == "H3 Team Slayer");
await WalkBack("the menu never shows: nothing is pressed", "4v4", new(MenuPage.Social) { Scoreboard = int.MaxValue },
    (m, r) => r == "MCC's menu did not show after the game" && m.Pressed.Count == 0);
await WalkBack("the player went to another window: stops at the first press", "h3-slayer", new(MenuPage.Social) { FocusFor = 0 },
    (m, r) => r == "MCC was no longer in front" && m.Searches.Count == 0);

string? Size(string size, string stats) => MenuReading.From("X", size, stats).Queue;
await Check("menu: every size is told apart by its numbers, in any order the reader gives them", _ => Task.CompletedTask,
    _ => Size("", "Player Count Max Party Size Team Size 16 8 8") == "8v8" && Size("", "8 Player Count 4 Max Party Size 4 Team Size") == "4v4" && Size("", "4 2 2") == "2v2" && Size("", "2 1 1") == "1v1"
      && Size("", "8 8 1") == "ffa" && Size("", "12 12 1") == "infection" && Size("", "2 2 2") == "firefight2" && Size("", "4 4 4") == "firefight4");
await Check("menu: the size text is used when the numbers are incomplete", _ => Task.CompletedTask,
    _ => Size("BVB (TEAM)", "Player Count Max Party Size 8 8") == "8v8" && Size("2 PLAYER (FIREFIGHT)", "") == "firefight2" && Size("", "4 4") is null && Size("2V2V2V2 (MULTI TEAM)", "") is null && Size("", "") is null);
await Check("menu: size and numbers that disagree are not trusted", _ => Task.CompletedTask, _ => Size("4V4 (TEAM)", "16 8 8") is null);
await Check("menu: PLAY needs the right 4v4 preset, not just the size", _ => Task.CompletedTask,
    _ => { var any = new DualQueue.MenuPath("4v4", "ANY"); bool Right(string name, string stats) => MenuReading.From(name, "", stats).Is(any);
        return Right("ANY", "8 4 4") && Right("ANV", "8 4 4") && !Right("SWAT", "8 4 4") && !Right(".GRIFBALL", "8 4 4") && !Right("", "8 4 4") && !Right("ANY", "16 8 8")
            && MenuReading.From("", "", "16 8 8").Is(new("8v8")); });

// ── Searching without MCC: MCC waits at its menu and only searches once a queue has a match ──
async Task FromMenu(World w)
{
    w.Learn(hopper: World.Four); w.Learn(); // MCC's last search (8v8) is the one copied
    w.Problem = w.Queue.StartIdle();
    await w.Until(() => w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight));
}
await Check("without MCC: every ticked queue is searched, MCC's own last queue too",
    async w => { await FromMenu(w); w.Rows = [.. w.Queue.Queues]; w.Queue.StopIdle(); },
    w => w.Problem is null && w.ToolboxHoppers.Length == 0 && w.Rows is [{ Name: "4v4" }, { Name: "8v8" }]
         && !w.Queue.IdleSearching && w.Queue.Status.StartsWith("Ready."));
await Check("without MCC: a match is taken by walking MCC there from its menu, with nothing to cancel",
    async w => { w.UseMenu(); await FromMenu(w); w.Match8v8("other", World.Eight); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && w.MenuPath?.Queue == "8v8" && w.LoggedPart("Menu switch from MCC's menu to 8v8") && w.Queue.WasHandedOver(w.MatchUri("m8")) && !w.SeatIn4v4);
await Check("without MCC: the player is asked to search when Auto-switch is off",
    async w => { await FromMenu(w); w.Match8v8("other", World.Eight); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && w.Asked && w.LoggedPart("8v8 FOUND. In MCC, search 8v8 within"));
// ── Auto-switch is read when a match is found, so it can be ticked at any time ──
await Check("Auto-switch ticked after the searches started, without MCC: the next match is walked",
    async w => { w.UseMenu(); w.Queue.AutoSwitch = false; await FromMenu(w); w.Queue.AutoSwitch = true; w.Match8v8("other", World.Eight); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && w.MenuPaths.Count == 1 && !w.Asked && w.LoggedPart("Menu switch from MCC's menu to 8v8"));
await Check("Auto-switch ticked after the searches started, beside MCC's search: the next match is walked",
    async w => { w.UseMenu(); w.Queue.AutoSwitch = false; await Both(w); w.Queue.AutoSwitch = true; w.Match8v8("other"); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && w.MenuPaths.Count == 1 && !w.Asked);
await Check("Auto-switch unticked after the searches started: the next match asks the player",
    async w => { w.UseMenu(); await FromMenu(w); w.Queue.AutoSwitch = false; w.PlayerSwitches = true; w.Match8v8("other", World.Eight); await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && w.MenuPaths.Count == 0 && w.Asked);
await Check("Auto-switch ticked while a match is already held: the menus are pressed for that match too",
    async w => { w.UseMenu(); w.Queue.AutoSwitch = false; await FromMenu(w); w.Match8v8("other", World.Eight); await w.Until(() => w.Asked); w.Queue.AutoSwitch = true; await w.Until(() => w.MccIn8v8); },
    w => w.MccIn8v8 && w.MenuPaths.Count == 1 && w.LoggedPart("Auto-switch was turned on while the match was held"));
await Check("Auto-switch ticked with under half of the held time left: nothing is pressed for that match",
    async w => { w.UseMenu(); w.Queue.AutoSwitch = false; await FromMenu(w); w.Match8v8("other", World.Eight); await w.Until(() => w.Asked); await Task.Delay(100); w.Queue.AutoSwitch = true; await w.Until(() => w.Queue.Status.Contains("given back")); w.Queue.StopIdle(); },
    w => w.MenuPaths.Count == 0 && w.Asked);
await Check("without MCC: the copy has no subscription and carries MCC's newest connection",
    async w =>
    {
        w.Learn(hopper: World.Four); w.Learn();
        w.Queue.ObserveSessionPut(new Uri("https://sessiondirectory.xboxlive.com/serviceconfigs/s/sessionTemplates/cascadesquadsession/sessions/sq"),
            """{"members":{"me":{"constants":{"system":{"xuid":"me"}},"properties":{"system":{"active":true,"connection":"newer"}}}}}""");
        w.Problem = w.Queue.StartIdle();
        await w.Until(() => w.Created.Count == 2);
        w.Queue.StopIdle();
    },
    w => w.Problem is null && w.Created.Count == 2 && w.Created.All(b => b.Contains("\"connection\":\"newer\"") && !b.Contains("subscription"))
         && w.Posted.All(p => (string?)p.Attributes["PartyID"] == "9"));
await Check("without MCC: needs one search in MCC first",
    w => { w.Queue.SetEnabled(true); w.Problem = w.Queue.StartIdle(); return Task.CompletedTask; },
    w => w.Problem!.StartsWith("Search any queue once in MCC") && w.ToolboxCalls == 0 && !w.Queue.IdleSearching);
await Check("without MCC: refused while MCC is searching",
    async w => { await Both(w); w.Problem = w.Queue.StartIdle(); w.MccCancels(); },
    w => w.Problem == "MCC is searching. Cancel its search first." && w.Tickets.Count == 0);
// A second run of the Toolbox on the same PC: it starts from the files the first run saved, and has seen nothing of MCC yet.
static async Task<bool> NextRun(World first, Func<World, Task> act, Func<World, bool> expect)
{
    using var next = new World(copyFrom: first);
    next.Queue.SetEnabled(true);
    await act(next);
    await next.Idle();
    bool tidy = !next.Tickets.Keys.Any(World.IsToolbox) && !next.Sessions.Keys.Any(World.IsToolbox);
    bool ok = expect(next) && tidy && !next.TimedOut;
    if (!ok) lock (next.Log) foreach (string line in next.Log) Console.WriteLine("      next run: " + line);
    return ok;
}
await Check("no search needed: a new run uses the saved search details, the party's ID from its squad and the newest latencies",
    async w =>
    {
        w.Learn(hopper: World.Four); w.Learn();
        w.Queue.ObserveMatchDocument(w.MatchUri("played"), """{"members":{"0":{"constants":{"system":{"xuid":"me"}},"properties":{"system":{"active":true,"serverMeasurements":{"east us":{"latency":7}}}}}}}""");
        w.Leads.Add(await NextRun(w, async n =>
        {
            n.SquadPut("sq2");
            n.SquadReadWithId("sq2", "55", "me");
            n.Problem = n.Queue.StartIdle();
            await n.Until(() => n.Created.Count == 2);
            n.Queue.StopIdle();
        }, n => n.Problem is null && n.Created.Count == 2
            && n.Created.All(b => b.Contains("\"connection\":\"fresh\"") && b.Contains("\"latency\":7") && !b.Contains("reserve_") && !b.Contains("subscription"))
            && n.Posted.Count == 2 && n.Posted.All(p => (string?)p.Attributes["PartyID"] == "55") && n.LoggedPart("from the saved search details")));
    },
    w => w.Leads is [true]);
await Check("no search needed: a new party gets a seat for each friend, shaped like an earlier party search's",
    async w =>
    {
        w.Learn(hopper: World.Four, squad: 2); w.Learn(squad: 2);
        w.Leads.Add(await NextRun(w, async n =>
        {
            n.SquadPut("sq2");
            n.SquadReadWithId("sq2", "56", "me", "pal");
            n.Problem = n.Queue.StartIdle();
            await n.Until(() => n.Created.Count == 2);
            n.Queue.StopIdle();
        }, n => n.Problem is null && n.Created.Count == 2 && n.Created.All(b => b.Contains("\"reserve_0\":{\"constants\":{\"system\":{\"initialize\":true,\"xuid\":\"pal\"}}}") && !b.Contains("friend0"))
            && n.Posted.All(p => (string?)p.Attributes["PartyID"] == "56")));
    },
    w => w.Leads is [true]);
await Check("no search needed: a party asks for one party search when none was ever seen",
    async w =>
    {
        w.Learn(hopper: World.Four); w.Learn();
        w.Leads.Add(await NextRun(w, n =>
        {
            n.SquadPut("sq2");
            n.SquadReadWithId("sq2", "56", "me", "pal");
            n.Problem = n.Queue.StartIdle();
            return Task.CompletedTask;
        }, n => n.Problem!.StartsWith("Search any queue once in MCC with a party") && n.Created.Count == 0));
    },
    w => w.Leads is [true]);
await Check("no search needed: waits for the party when nothing of MCC was seen yet",
    async w =>
    {
        w.Learn(hopper: World.Four); w.Learn();
        w.Leads.Add(await NextRun(w, n => { n.Problem = n.Queue.StartIdle(); return Task.CompletedTask; },
            n => n.Problem!.StartsWith("Waiting to see MCC's party") && n.Created.Count == 0));
    },
    w => w.Leads is [true]);
await Check("no search needed: QUEUE reads MCC's party from Xbox when the Toolbox was opened after MCC",
    async w =>
    {
        w.Learn(hopper: World.Four); w.Learn();
        w.Leads.Add(await NextRun(w, async n =>
        {
            n.XboxSquad = "sqx";
            n.Queue.IdleAuto = true;
            await n.Until(() => n.Created.Count == 2);
            n.Queue.IdleAuto = false;
        }, n => n.Created.Count == 2 && n.Created.All(b => b.Contains("\"connection\":\"fresh\"")) && n.Posted.All(p => (string?)p.Attributes["PartyID"] == "55")));
    },
    w => w.Leads is [true]);
await Check("no search needed: a party that changed since MCC's last search is searched with the saved details",
    async w =>
    {
        w.Learn(hopper: World.Four); w.Learn(); w.Learn(hopper: World.Four, squad: 2); w.Learn(squad: 2); // MCC's last search was the party's
        w.SquadReadWithId("sq", "57", "me");
        w.Problem = w.Queue.StartIdle();
        await w.Until(() => w.Created.Count == 2);
        w.Queue.StopIdle();
    },
    w => w.Problem is null && w.Created.Count == 2 && w.Created.All(b => !b.Contains("reserve_")) && w.Posted.All(p => (string?)p.Attributes["PartyID"] == "57"));
await Check("without MCC: a party's copy keeps the friends' reserved seats",
    async w => { w.Learn(hopper: World.Four, squad: 2); w.Learn(squad: 2); w.SquadRead("sq", "me", "me", "friend0"); w.Problem = w.Queue.StartIdle(); await w.Until(() => w.Created.Count == 2); w.Queue.StopIdle(); },
    w => w.Problem is null && w.Created.Count == 2 && w.Created.All(b => b.Contains("reserve_0") && b.Contains("friend0")));
await Check("without MCC: searching in MCC yourself takes over",
    async w => { await FromMenu(w); w.Search(); await w.Until(() => !w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight)); w.Rows = [.. w.Queue.Queues]; w.MccCancels(); },
    w => w.Rows is [{ Name: "4v4" }, { Name: "8v8" }] && w.Tickets.Count == 0 && !w.Queue.IdleSearching);
await Check("without MCC: searches that run out start again",
    async w =>
    {
        await FromMenu(w);
        await w.Until(() => w.Queue.Queues.All(q => q.State == "searching"));
        w.ExpireToolboxSearches();
        await w.Until(() => w.Posted.Count >= 4 && w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight));
        w.Queue.StopIdle();
    },
    w => w.Posted.Count >= 4 && w.LoggedPart("Starting them again") && !w.Queue.IdleSearching);
await Check("without MCC: Xbox refusing every search is not repeated",
    async w => { w.Refused.Add(World.Four); w.Refused.Add(World.Eight); w.Learn(hopper: World.Four); w.Learn(); w.Problem = w.Queue.StartIdle(); await w.Until(() => w.Queue.Status.StartsWith("Xbox refused the searches")); },
    w => w.Posted.Count == 0 && !w.Queue.IdleSearching && w.Queue.Status.EndsWith("Turn QUEUE off and on to try again."));
await Check("without MCC: after a game it waits for the player while QUEUE is off",
    async w => { w.UseMenu(); await FromMenu(w); w.Match8v8("other", World.Eight); await w.Until(() => w.Queue.Status.Contains("connecting")); await Task.Delay(350); w.MccLeaves8v8(); },
    w => w.Queue.Status == "Game over. Turn on QUEUE to search again." && !w.Queue.IdleSearching && w.MenuPaths.Count == 1);
await Check("without MCC: after a failed connection MCC's own new search is cancelled, so it waits at its menu again",
    async w => { w.UseMenu(); await FromMenu(w); w.Match8v8("other", World.Eight); await w.Until(() => w.Queue.Status.Contains("connecting")); w.MccLeaves8v8(); w.Search(hopper: World.Eight); await w.Until(() => w.Queue.Status.StartsWith("MCC is back at its menu")); },
    w => w.MenuPaths.Count == 2 && w.MenuPaths[1] is { CancelOnly: true, Queue: "8v8" } && w.LoggedPart("Taking MCC back to its menu once it searches again")
      && w.LoggedPart("Menu switch back from 8v8 to MCC's menu") && w.Tickets.Count == 0 && !w.Queue.IdleSearching);
await Check("without MCC: MCC's search cannot be cancelled, the player is told",
    async w => { w.UseMenu(); w.ReturnProblem = "MCC did not cancel its search"; await FromMenu(w); w.Match8v8("other", World.Eight); await w.Until(() => w.Queue.Status.Contains("connecting")); w.MccLeaves8v8(); w.Search(hopper: World.Eight);
        await w.Until(() => w.Queue.Status.StartsWith("Could not take MCC back")); w.MccCancels(); },
    w => w.Queue.Status == "Could not take MCC back to its menu: MCC did not cancel its search. Cancel its search in MCC and QUEUE carries on.");
await Check("without MCC, switching by hand: after a failed connection nothing is pressed, and MCC's next search runs every queue",
    async w => { await FromMenu(w); w.Match8v8("other", World.Eight); await w.Until(() => w.Queue.Status.Contains("connecting")); w.MccLeaves8v8(); w.Search(hopper: World.Eight); await w.Until(() => w.HasToolboxSearch(World.Four)); w.MccCancels(); },
    w => w.Queue.Status.StartsWith("Ready.") && w.MenuPaths.Count == 0 && w.LoggedPart("Multi Queue stays on"));
await Check("without MCC: a search the player starts a while after a game is left alone",
    async w => { w.UseMenu(); await FromMenu(w); w.Match8v8("other", World.Eight); await w.Until(() => w.Queue.Status.Contains("connecting")); await Task.Delay(350); w.MccLeaves8v8();
        await Task.Delay(300); w.Search(hopper: World.Eight); await w.Until(() => w.HasToolboxSearch(World.Four)); w.MccCancels(); },
    w => w.MenuPaths.Count == 1 && w.LoggedPart("it came too late to be the one MCC starts by itself"));
await Check("toggle: a lobby that breaks up late was no game: MCC's own search is cancelled and every queue is searched again from its menu",
    async w =>
    {
        w.UseMenu(); w.Learn(hopper: World.Four); w.Learn(); w.Queue.IdleAuto = true;
        await w.Until(() => w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight));
        w.Match8v8("other", World.Eight); await w.Until(() => w.Queue.Status.Contains("connecting"));
        await Task.Delay(350); w.MccLeaves8v8(); w.Search(hopper: World.Eight);
        await w.Until(() => w.LoggedPart("MCC is back at its menu. Searching again without MCC") && w.Queue.IdleSearching && w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight));
        w.Queue.IdleAuto = false;
    },
    w => w.MenuPaths.Count == 2 && w.MenuPaths[1].CancelOnly && w.LoggedPart("MCC is searching again by itself") && !w.Queue.IdleSearching);
// ── The toggle: searching without MCC whenever it sits at its menu ──
await Check("toggle: starts by itself once MCC sits at its menu",
    async w => { w.Learn(hopper: World.Four); w.Learn(); w.Queue.IdleAuto = true; await w.Until(() => w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight)); w.Queue.IdleAuto = false; },
    w => !w.Queue.IdleSearching && !w.Queue.IdleAuto && w.Logged("Search without MCC turned off"));
await Check("toggle: waits while MCC searches by itself, and starts again once that search is cancelled",
    async w =>
    {
        w.Learn(hopper: World.Four); w.Learn(); w.Search(); await w.Until(() => w.Has8v8Search);
        w.Queue.IdleAuto = true; await Task.Delay(150);
        w.Problem = w.Queue.IdleSearching ? "searched beside MCC" : null;
        w.MccCancels();
        await w.Until(() => w.Queue.IdleSearching && w.HasToolboxSearch(World.Four));
        w.Queue.IdleAuto = false;
    },
    w => w.Problem is null && !w.Queue.IdleSearching);
await Check("toggle: waits while MCC searches with nothing else ticked",
    async w => { w.Learn(); w.Queue.Select(["4v4"]); w.Search(); w.Queue.IdleAuto = true; await Task.Delay(150); w.Problem = w.Queue.IdleSearching ? "searched beside MCC" : null; w.Queue.IdleAuto = false; w.MccCancels(); },
    w => w.Problem is null && w.ToolboxCalls == 0);
await Check("toggle: after a game it searches again",
    async w =>
    {
        w.UseMenu(); w.Learn(hopper: World.Four); w.Learn(); w.Queue.IdleAuto = true;
        await w.Until(() => w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight));
        w.Match8v8("other", World.Eight); await w.Until(() => w.Queue.Status.Contains("connecting"));
        await Task.Delay(350); w.MccLeaves8v8();
        await w.Until(() => w.Queue.IdleSearching && w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight));
        w.Problem = w.LoggedPart("Game over. Searching again without MCC") ? null : "no game-over message";
        w.Queue.IdleAuto = false;
    },
    w => w.Problem is null && w.MenuPaths.Count == 1 && !w.Queue.IdleSearching);
await Check("toggle: after a game MCC sits on FIND GAME with its lobby: nothing is searched until its menu is back",
    async w =>
    {
        w.UseMenu(); w.Learn(hopper: World.Four); w.Learn(); w.Queue.IdleAuto = true;
        await w.Until(() => w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight));
        w.Match8v8("other", World.Eight); await w.Until(() => w.Queue.Status.Contains("connecting"));
        await Task.Delay(350); w.Look = MenuPage.Searching; w.MccLeaves8v8();
        await w.Until(() => w.Queue.Status.StartsWith("Waiting: MCC is still on FIND GAME"));
        await Task.Delay(300); // many looks
        w.Problem = w.Queue.IdleSearching || w.HasToolboxSearch(World.Four) || w.HasToolboxSearch(World.Eight) ? "searched while MCC was on FIND GAME" : null;
        w.Look = MenuPage.Social;
        await w.Until(() => w.Queue.IdleSearching && w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight));
        w.Queue.IdleAuto = false;
    },
    w => w.Problem is null && w.MenuPaths.Count == 1 && !w.Queue.IdleSearching && w.Log.Count(l => l.Contains("still on its FIND GAME screen")) == 1);
await Check("toggle: on FIND GAME MCC searches again by itself: the other queues start beside that search",
    async w =>
    {
        w.Learn(hopper: World.Four); w.Learn(); w.Look = MenuPage.Searching; w.Queue.IdleAuto = true;
        await w.Until(() => w.Queue.Status.StartsWith("Waiting: MCC is still on FIND GAME"));
        w.Search(); await w.Until(() => w.Has8v8Search);
        w.Problem = w.Queue.IdleSearching ? "searched as if MCC waited at its menu" : null;
        w.Queue.IdleAuto = false; w.MccCancels();
    },
    w => w.Problem is null);
await Check("toggle: a screen that cannot be read does not hold the searches back",
    async w => { w.Learn(hopper: World.Four); w.Learn(); w.Look = MenuPage.Unknown; w.Queue.IdleAuto = true; await w.Until(() => w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight)); w.Queue.IdleAuto = false; },
    w => !w.Queue.IdleSearching);
await Check("menu: the heading is recognised with the network overlay's text read beside it", _ => Task.CompletedTask,
    _ => MenuPlace.PageOf("KB'S i packe FIND GAME") == MenuPage.Searching && MenuPlace.PageOf("SOCIAL GAMES 0 KB/s") == MenuPage.Social
      && MenuPlace.PageOf("KB/s 1 packet") == MenuPage.Unknown && MenuPlace.PageOf("") == MenuPage.Unknown);
await Check("toggle: not while MCC is in a match it found itself",
    async w => { w.Learn(hopper: World.Four); w.Learn(); w.Search(); await w.Until(() => w.Has8v8Search); w.Match4v4(); w.MccReads(); w.Queue.IdleAuto = true; await Task.Delay(150); w.Problem = w.Queue.IdleSearching ? "searched in a match" : null; w.Queue.IdleAuto = false; },
    w => w.Problem is null && w.MccIn4v4);
await Check("toggle: a reason it cannot start is said once, and it starts as soon as it can",
    async w =>
    {
        w.Queue.SetEnabled(true); w.Queue.IdleAuto = true;
        await w.Until(() => w.Queue.Status.StartsWith("Search without MCC is waiting: Search any queue once"));
        await Task.Delay(400); // several retries
        w.Learn(hopper: World.Four); w.Learn();
        await w.Until(() => w.Queue.IdleSearching && w.HasToolboxSearch(World.Eight));
        w.Queue.IdleAuto = false;
    },
    w => { lock (w.Log) return w.Log.Count(l => l.StartsWith("Search without MCC is waiting")) == 1 && !w.Queue.IdleSearching; });
await Check("toggle: searches that end at once are retried after a pause, not at once",
    async w =>
    {
        w.Refused.Add(World.Four); w.Refused.Add(World.Eight); w.Learn(hopper: World.Four); w.Learn(); w.Queue.IdleAuto = true;
        await w.Until(() => w.Queue.Status.StartsWith("Xbox refused the searches"));
        await Task.Delay(100); // inside the pause
        w.Count = w.LogCount("Searching without MCC");
        await Task.Delay(300);
        w.Queue.IdleAuto = false;
    },
    w => w.Count == 1 && w.LogCount("Searching without MCC") >= 2 && w.LoggedPart("Trying again in"));
await Check("toggle: turning it off ends the searches",
    async w => { w.Learn(hopper: World.Four); w.Learn(); w.Queue.IdleAuto = true; await w.Until(() => w.HasToolboxSearch(World.Eight)); w.Queue.IdleAuto = false; },
    w => w.Tickets.Count == 0 && !w.Queue.IdleSearching);
// Searching without MCC: the player sits idle on Social Games or Competitive Games, and the match may need the other one.
async Task WalkIdle(string name, string to, FakeMenu menu, Func<FakeMenu, string?, bool> expect) => await Check("walk from idle: " + name,
    async _ => { menu.Idle = true; var path = DualQueue.PathTo(Queue(to));
        if (menu.Party) path = path with { Party = true, PartyHere = () => true };
        menu.Result = await new MccMenuWalk(menu, _ => { }) { Pace = menu.Pace }.RunAsync(path, Task.CompletedTask, default); }, _ => expect(menu, menu.Result));
await WalkIdle("Social Games to a ranked playlist", "h3-slayer", new(MenuPage.Social), (m, _) => Searched(m, "H3 Team Slayer"));
await WalkIdle("Social Games to another ranked playlist", "invasion", new(MenuPage.Social), (m, _) => Searched(m, "Halo: Reach Invasion"));
await WalkIdle("Competitive Games to a social preset", "4v4", new(MenuPage.Competitive) { Playlist = 2 }, (m, _) => Searched(m, "ANY"));
await WalkIdle("Competitive Games to Big Team", "8v8", new(MenuPage.Competitive) { Playlist = 5 }, (m, _) => Searched(m, "BIG TEAM BATTLE"));
await WalkIdle("Competitive Games to another playlist on the same screen", "h3-slayer", new(MenuPage.Competitive) { Playlist = 4 }, (m, _) => Searched(m, "H3 Team Slayer"));
await WalkIdle("Social Games to another preset on the same screen", "infection", new(MenuPage.Social), (m, _) => Searched(m, "INFECTION"));
await WalkIdle("after a game, Back goes to the main menu: Social to ranked", "h3-slayer", new(MenuPage.Social) { BackToMain = true }, (m, _) => Searched(m, "H3 Team Slayer"));
await WalkIdle("after a game, Back goes to the main menu: Competitive to social", "4v4", new(MenuPage.Competitive) { BackToMain = true, Playlist = 3 }, (m, _) => Searched(m, "ANY"));
await WalkIdle("highlight left on GAME SIZE", "h3-slayer", new(MenuPage.Social) { Row = 2 }, (m, _) => Searched(m, "H3 Team Slayer"));
await WalkIdle("player list open over Competitive Games", "4v4", new(MenuPage.Competitive) { Roster = true, Playlist = 1 }, (m, _) => Searched(m, "ANY"));
await WalkIdle("party: asked to bring the party when changing screens", "h3-slayer", new(MenuPage.Social) { Party = true, Asks = true, OnYes = true }, (m, _) => Searched(m, "H3 Team Slayer") && m.Brought);
await WalkIdle("sitting on the Multiplayer menu", "h3-slayer", new(MenuPage.Multiplayer), (m, _) => Searched(m, "H3 Team Slayer"));
await WalkIdle("sitting on the main menu", "4v4", new(MenuPage.Main), (m, _) => Searched(m, "ANY"));
// 2026-12-19 12:59, 13:12, 23:27: Enter on MULTIPLAYER showed a transition without menu text for more than 2.5 s (the old wait). Pace 0.02 makes 100 ms here 5 s.
await WalkIdle("after a game, slow transitions to and from the main menu: Social to ranked", "h3-slayer", new(MenuPage.Social) { BackToMain = true, TransitionMs = 100 }, (m, _) => Searched(m, "H3 Team Slayer"));
await WalkIdle("after a game, slow transitions: Competitive to social", "8v8", new(MenuPage.Competitive) { BackToMain = true, TransitionMs = 100, Playlist = 2 }, (m, _) => Searched(m, "BIG TEAM BATTLE"));
await WalkIdle("after a game, slow transitions in a party", "h3-slayer", new(MenuPage.Social) { BackToMain = true, TransitionMs = 100, Party = true }, (m, _) => Searched(m, "H3 Team Slayer"));
await WalkIdle("a transition that never ends stops cleanly", "h3-slayer", new(MenuPage.Social) { BackToMain = true, TransitionMs = int.MaxValue },
    (m, r) => r == "the Multiplayer menu did not open" && m.Searches.Count == 0 && m.Pressed is [MenuKey.Escape]);
await WalkBack("slow transitions to and from the main menu", "h3-slayer", new(MenuPage.Social) { BackToMain = true, TransitionMs = 100 },
    (m, r) => r is null && m.Page == MenuPage.Competitive && m.Highlighted == "H3 Team Slayer");
await Check("menu walk from the menu presses no Escape",
    async world => { var m = new FakeMenu(MenuPage.Social) { Idle = true };
        world.Leads.Add(await new MccMenuWalk(m, _ => { }) { Pace = m.Pace }.RunAsync(DualQueue.PathTo(Queue("8v8")), Task.CompletedTask, default) is null && Searched(m, "BIG TEAM BATTLE") && !m.Pressed.Contains(MenuKey.Escape)); },
    w => w.Leads is [true]);

async Task QueueGame(World w)
{
    w.UseMenu(); w.Learn(hopper: World.Four); w.Learn(); w.Queue.IdleAuto = true;
    await w.Until(() => w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight));
    w.Match8v8("other", World.Eight); await w.Until(() => w.Queue.Status.Contains("connecting"));
    await Task.Delay(350);
}
await Check("QUEUE: MCC stays at its menu after a game: nothing is pressed, and every queue is searched again",
    async w => { await QueueGame(w); w.Look = MenuPage.Unknown; w.Report = DateTime.UtcNow.AddSeconds(1); await Task.Delay(60); w.Look = MenuPage.Social; w.MccLeaves8v8(); await w.Until(() => w.Queue.IdleSearching); await Task.Delay(100); w.Queue.IdleAuto = false; },
    w => w.MenuPaths.Count == 1);
await Check("QUEUE: MCC searches again by itself after a game (5 s after on 2026-12-22): that search is cancelled and every queue is searched from its menu",
    async w =>
    {
        await QueueGame(w); w.Look = MenuPage.Unknown; w.Report = DateTime.UtcNow.AddSeconds(1); await Task.Delay(60); w.MccLeaves8v8();
        await Task.Delay(250); w.Look = MenuPage.Social; w.Search(hopper: World.Eight);
        await w.Until(() => w.LoggedPart("MCC is back at its menu. Searching again without MCC") && w.Queue.IdleSearching && w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight));
        w.Queue.IdleAuto = false;
    },
    w => w.MenuPaths.Count == 2 && w.MenuPaths[1].CancelOnly && w.LoggedPart("MCC is searching again by itself"));
await Check("QUEUE: MCC's own search after a failed connection finds a match before Escape is taken: MCC is not joined to it, and the seat is given back",
    async w =>
    {
        w.UseMenu(); w.Learn(hopper: World.Four); w.Learn(); w.Queue.IdleAuto = true;
        await w.Until(() => w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight));
        w.Match8v8("other", World.Eight); await w.Until(() => w.Queue.Status.Contains("connecting")); w.MccLeaves8v8();
        w.MenuDelay = 150; w.Search(hopper: World.Eight); await w.Until(() => w.MenuPaths.Count == 2);
        w.Match4v4(); w.MccReads(); w.MccReads(); w.Leads.Add(!w.MccIn4v4);
        await w.Until(() => !w.SeatIn4v4 && w.LoggedPart("MCC is back at its menu. Searching again without MCC") && w.Queue.IdleSearching);
        w.Queue.IdleAuto = false;
    },
    w => w.Leads is [true] && !w.MccIn4v4 && !w.SeatIn4v4 && w.MenuPaths[1].CancelOnly && w.Log.Count(l => l.Contains("MCC is not joined to it, and the seat is given back")) == 1);
await Check("QUEUE: MCC's own search after a played game finds a match while it is being cancelled: MCC is not joined to it, and the seat is given back",
    async w =>
    {
        await QueueGame(w); w.Look = MenuPage.Unknown; w.Report = DateTime.UtcNow.AddSeconds(1); await Task.Delay(60); w.MccLeaves8v8();
        await Task.Delay(100); w.Count = w.MenuPaths.Count; w.MenuDelay = 150; w.Search(hopper: World.Eight); await w.Until(() => w.MenuPaths.Count == w.Count + 1);
        w.Match4v4(); w.MccReads(); w.MccReads(); w.Leads.Add(!w.MccIn4v4);
        await w.Until(() => !w.SeatIn4v4 && w.LoggedPart("MCC is back at its menu. Searching again without MCC") && w.Queue.IdleSearching);
        w.Queue.IdleAuto = false;
    },
    w => w.Leads is [true] && !w.MccIn4v4 && !w.SeatIn4v4 && w.MenuPaths[^1].CancelOnly && w.Log.Count(l => l.Contains("MCC is not joined to it, and the seat is given back")) == 1);
await Check("QUEUE: MCC's own search found a match that was given back, and then cannot be cancelled: the player is told it will find nothing",
    async w =>
    {
        w.UseMenu(); w.ReturnProblem = "MCC did not cancel its search"; w.Learn(hopper: World.Four); w.Learn(); w.Queue.IdleAuto = true;
        await w.Until(() => w.HasToolboxSearch(World.Four) && w.HasToolboxSearch(World.Eight));
        w.Match8v8("other", World.Eight); await w.Until(() => w.Queue.Status.Contains("connecting")); w.MccLeaves8v8();
        w.MenuDelay = 150; w.Search(hopper: World.Eight); await w.Until(() => w.MenuPaths.Count == 2);
        w.Match4v4(); w.MccReads(); await w.Until(() => w.Queue.Status.StartsWith("Could not cancel MCC's search")); w.MccReads(); w.Leads.Add(!w.MccIn4v4);
        w.Queue.IdleAuto = false; w.MccCancels();
    },
    w => w.Leads is [true] && w.Queue.Status == "Could not cancel MCC's search: MCC did not cancel its search. The match it found was given back, so it will not find another. Cancel it in MCC and QUEUE carries on.");
await Check("QUEUE: a game MCC found itself ends and MCC searches again by itself: cancelled too",
    async w =>
    {
        w.UseMenu(); w.Learn(hopper: World.Four); w.Learn(); w.Search(); await w.Until(() => w.Has8v8Search); w.Match4v4(); w.MccReads();
        w.Queue.IdleAuto = true; await Task.Delay(350); w.Look = MenuPage.Unknown; w.Report = DateTime.UtcNow.AddSeconds(1); await Task.Delay(60); w.MccLeaves("m4");
        await Task.Delay(100); w.Look = MenuPage.Social; w.Search();
        await w.Until(() => w.LoggedPart("MCC is back at its menu. Searching again without MCC") && w.Queue.IdleSearching);
        w.Queue.IdleAuto = false;
    },
    w => w.MenuPaths is [{ CancelOnly: true }]);
await Check("QUEUE off: after a switched game MCC searches that queue again by itself: it is taken back to its own queue",
    async w => { await PlayedSwitch(w); w.MenuDelay = 5000; w.Look = MenuPage.Unknown; w.Report = DateTime.UtcNow.AddSeconds(1); await Task.Delay(60); w.MccLeaves8v8(); await w.Until(() => w.MenuPaths.Count == 2);
        await Task.Delay(250); w.MenuDelay = 0; w.Search(hopper: World.Eight);
        await w.Until(() => w.LoggedPart("MCC is back in 4v4") && w.HasToolboxSearch(World.Eight)); w.MccCancels(); },
    w => w.MenuPaths.Count == 3 && w.MenuPaths[2] is { AfterGame: false, CancelOnly: false, Queue: "4v4" } && w.LoggedPart("again by itself after the game. Taking MCC back to 4v4"));
await Check("QUEUE: Multi Queue turned off during the game: nothing is pressed",
    async w => { await QueueGame(w); w.Queue.IdleAuto = false; w.Queue.SetEnabled(false); await w.GameEnds(); w.MccLeaves8v8(); await Task.Delay(200); },
    w => w.MenuPaths.Count == 1);
await Check("QUEUE off: a game MCC found itself ends: its own next search is left alone",
    async w => { w.UseMenu(); await Both(w); w.Match4v4(); w.MccReads(); await Task.Delay(350); await w.GameEnds(); w.MccLeaves("m4"); await Task.Delay(200); },
    w => w.MenuPaths.Count == 0);

Console.WriteLine(failed == 0 ? "\nAll checks passed." : $"\n{failed} check(s) failed.");
return failed;

sealed class World : IDisposable
{
    const string Sessions_ = "https://sessiondirectory.xboxlive.com/serviceconfigs/s/sessionTemplates/";
    const string Hoppers = "https://smartmatch.xboxlive.com/serviceconfigs/s/hoppers/";
    public const string Four = "Cascade8PTeamMix", Eight = "Cascade16PTeamMix", Two = "Cascade4PTeamMix", Ffa = "Cascade8PFFAMix", Infection = "Cascade12PFFAMix";
    public const string LeaveBody = "{\"members\":{\"me\":null}}";
    public const string ActiveBody = "{\"members\":{\"me\":{\"properties\":{\"system\":{\"active\":true}}}}}";

    readonly string _folder = Directory.CreateTempSubdirectory("dual-queue-check-").FullName;
    readonly object _gate = new();
    public readonly Dictionary<string, string> Tickets = [];                          // session -> hopper, while searching
    public readonly Dictionary<string, (string Status, string? Target)> Sessions = [];
    public readonly List<string> Log = [];
    public readonly DualQueue Queue;
    public string? XboxSquad; // the squad Xbox lists for the player, read by the Toolbox itself
    /// <summary>MCC's squad as Xbox sends it: with the party's ID, and MCC's live connection on the player's own seat.</summary>
    public void SquadReadWithId(string name, string partyId, params string[] members) => Queue.ObserveSquad(new Uri(Sessions_ + "cascadesquadsession/sessions/" + name), SquadDocument(partyId, members));
    static string SquadDocument(string partyId, string[] members) => new JsonObject
    {
        ["members"] = new JsonObject(members.Select((m, i) => KeyValuePair.Create($"{i}", (JsonNode?)new JsonObject
        {
            ["constants"] = new JsonObject { ["system"] = new JsonObject { ["xuid"] = m } },
            ["properties"] = new JsonObject { ["system"] = new JsonObject { ["active"] = true, ["connection"] = m == "me" ? "fresh" : "theirs" } },
        }))),
        ["properties"] = new JsonObject { ["custom"] = new JsonObject { ["host_xuid"] = members[0], ["halo_squad_session_id"] = partyId } },
    }.ToJsonString();
    public bool SeatIn8v8, SeatIn4v4, MccIn8v8, MccIn4v4, Refuse8v8, TimedOut;
    public bool CancelNotifies = true, MccJoins8v8 = true;
    public int ToolboxCalls;
    public Action? BeforeDelete, BeforeNudge; // BeforeNudge: right after MCC switched, before the held match reaches it
    public IReadOnlyList<DualQueue.QueueRow> Rows = [];
    public int? Count;
    public string? HeldSize, ToldQueue, ToldTicket;
    readonly Dictionary<string, string> _hoppers = [];
    public string MatchName = "m8";
    public bool StillSearching, NormalIsSwap;
    public int Expected;
    public string[] Found = [];
    public Uri MatchUri(string name) => new(Sessions_ + "CascadeMatchmaking/sessions/" + name);
    public int MostTickets;
    public bool MccDone => _mccDone;
    string _mcc = "", _host = "";
    bool _mccDone;

    public bool PlayerSwitches = true, Asked;
    public int Squad = 1, SwitchPartyChange;
    public readonly List<long> Submitted = [];
    // Every search request the Toolbox sent (start or cancel), as the fake Xbox received it.
    public readonly List<long> SearchCalls = [];
    public int Throttled; // this many search starts are answered 429 first
    public long FirstThrottle, Waited;
    public int MostSearchCallsWithin(int ms) { lock (_gate) return SearchCalls.Count == 0 ? 0 : SearchCalls.Max(at => SearchCalls.Count(other => other >= at && other - at < ms)); }
    public readonly List<string> Created = [];
    public readonly HashSet<string> Refused = [];

    public readonly List<bool> Leads = [];
    public void SquadPut(string name) => Queue.ObserveSessionPut(new Uri(Sessions_ + "cascadesquadsession/sessions/" + name), """{"members":{"me":{"constants":{"system":{"xuid":"me"}},"properties":{"system":{"active":true}}}}}""");
    public void SquadRead(string name, string host, params string[] members) => Queue.ObserveSquad(new Uri(Sessions_ + "cascadesquadsession/sessions/" + name), new JsonObject
    {
        ["members"] = new JsonObject(members.Select((m, i) => KeyValuePair.Create($"{i}", (JsonNode?)new JsonObject { ["constants"] = new JsonObject { ["system"] = new JsonObject { ["xuid"] = m } } }))),
        ["properties"] = new JsonObject { ["custom"] = new JsonObject { ["host_xuid"] = host } },
    }.ToJsonString());

    public DualQueue.MenuPath? MenuPath;
    /// <summary>What MCC's screen shows when the Toolbox only looks at it.</summary>
    public volatile MenuPage Look = MenuPage.Social;
    public readonly List<DualQueue.MenuPath> MenuPaths = [];
    public string? ReturnProblem;
    /// <summary>When MCC last wrote its report of a finished game.</summary>
    public DateTime? Report;
    /// <summary>The game ends: MCC writes its report and shows its scoreboard, then the screen it searches again from.</summary>
    public async Task GameEnds()
    {
        Look = MenuPage.Unknown;
        Report = DateTime.UtcNow.AddSeconds(1);
        await Task.Delay(60);
        Look = MenuPage.Searching;
    }
    public int MenuDelay;
    public bool MenuStopped;

    /// <summary>Turns automatic switching on with a fake MCC menu.</summary>
    public void UseMenu(string? problem = null, bool searches = true, string? landsIn = null, string title = "x")
    {
        PlayerSwitches = false;
        Queue.AutoSwitch = true;
        Queue.PressMenus = async (path, searchStopped, stop) =>
        {
            MenuPath = path;
            lock (MenuPaths) MenuPaths.Add(path);
            bool back = MenuPaths.Count > 1; // the walk back after a failed connection
            try { await Task.Delay(MenuDelay, stop); } catch (OperationCanceledException) { MenuStopped = true; throw; }
            if (path.AfterGame)
            {
                while (Look == MenuPage.Searching) await Task.Delay(5, stop); // the real walk waits for a menu
                return ReturnProblem;
            }
            if ((back ? ReturnProblem : problem) is { } stopped) return stopped;
            MccCancels();
            await searchStopped.WaitAsync(TimeSpan.FromSeconds(1), stop);
            if (path.CancelOnly) return null; // back at the menu: nothing is searched
            if (searches) Search(squad: back ? Squad : 1, hopper: back ? DualQueue.All.First(q => q.Key == path.Queue).Hopper : landsIn ?? World.Eight, title: title);
            return null;
        };
    }

    public World(TimeSpan? window = null, TimeSpan? returnWait = null, World? copyFrom = null)
    {
        if (copyFrom is not null) foreach (string file in Directory.GetFiles(copyFrom._folder)) File.Copy(file, Path.Combine(_folder, Path.GetFileName(file)));
        Queue = new DualQueue(Send, line => { lock (Log) Log.Add(line); }, key => Path.Combine(_folder, key + ".json"))
    {
        SwitchWait = TimeSpan.FromMilliseconds(150),
        PollInterval = TimeSpan.FromMilliseconds(5),
        SlowPollInterval = TimeSpan.FromMilliseconds(5),
        RetryInterval = TimeSpan.FromMilliseconds(5),
        SearchWindow = window ?? TimeSpan.FromMilliseconds(1),
        MenuWait = TimeSpan.FromMilliseconds(40),
        PartyExtra = TimeSpan.Zero,
        TapWait = TimeSpan.FromMilliseconds(80),
        JoinWait = TimeSpan.FromMilliseconds(250),
        ConnectWindow = TimeSpan.FromMilliseconds(300),
        ReturnWait = returnWait ?? TimeSpan.FromSeconds(5),
        OwnSearchWait = TimeSpan.FromMilliseconds(150),
        LobbyTime = TimeSpan.FromMilliseconds(100),
        IdleRestartAfter = TimeSpan.FromMilliseconds(20),
        IdleLook = TimeSpan.FromMilliseconds(5),
        IdleSettle = TimeSpan.FromMilliseconds(30),
        IdleRetry = TimeSpan.FromMilliseconds(150),
        ReportLook = TimeSpan.FromMilliseconds(5),
        AutoSearchWait = TimeSpan.FromMilliseconds(400),
    };
        Queue.LookAtMenu = () => Task.FromResult(Look);
        Queue.GameReport = () => Report;
        // The player hears the alert, cancels, and searches the size that was found.
        Queue.SwitchRequested += size =>
        {
            Asked = true;
            if (PlayerSwitches) _ = Task.Run(() => { MccCancels(); var to = DualQueue.All.Single(q => q.Name == size); Search(hopper: to.Hopper, squad: Squad + SwitchPartyChange, title: SwitchTitle ?? to.Title ?? "x"); });
        };
    }

    public static bool IsToolbox(string session) => !session.StartsWith("mcc-");
    public bool Has8v8Search { get { lock (_gate) return Tickets.ContainsValue(World.Eight); } }
    public bool HasToolboxSearch(string hopper) { lock (_gate) return Tickets.Any(t => t.Value == hopper && IsToolbox(t.Key)); }
    public bool Logged(string start) { lock (Log) return Log.Any(l => l.StartsWith(start)); }

    string Ticket(string session, string build, string title) => new JsonObject
    {
        ["giveUpDuration"] = 120,
        ["ticketSessionRef"] = new JsonObject { ["name"] = session },
        ["ticketAttributes"] = new JsonObject { ["PartyID"] = "9", ["GameMode"] = $"1-{title}-default-0-{build}", ["AverageGroupSkillLevel"] = Rank, ["AllowedPlatforms"] = new JsonArray("HavePC"), ["AllowedInputDevices"] = new JsonArray(Input), ["AllowedGameModes"] = new JsonArray([.. Modes.Select(m => (JsonNode)m)]) },
    }.ToJsonString();

    public void Learn(string build = "1_1", string hopper = World.Eight, int squad = 1, string title = "x")
    {
        Queue.SetEnabled(false); // learning works while off, and starts no searches
        ObserveCreate("mcc-learn", squad);
        Queue.ObserveTicketAccepted(new Uri(Hoppers + hopper), Ticket("mcc-learn", build, title), "{\"ticketId\":\"mcc-learn\"}");
        Queue.ObserveTicketDelete(new Uri(Hoppers + hopper + "/tickets/mcc-learn")); // the player cancels it, as when learning for real
        Queue.SetEnabled(true);
    }

    public bool LoggedPart(string part) { lock (Log) return Log.Any(l => l.Contains(part)); }

    public string Told = "";

    public void Search(int squad = 1, string hopper = World.Four, string title = "x", string build = "1_1")
    {
        _mcc = "mcc-" + Guid.NewGuid();
        _mccDone = false;
        lock (_gate) { Sessions[_mcc] = ("searching", null); Tickets[_mcc] = _hoppers[_mcc] = hopper; }
        Squad = squad;
        if (Seen) ObserveCreate(_mcc, squad);
        Queue.ObserveTicketAccepted(new Uri(Hoppers + hopper), Ticket(_mcc, build, title), $"{{\"ticketId\":\"{_mcc}\"}}");
    }

    public bool Seen = true;
    public int Rank = 1;
    public string? SwitchTitle;
    public string[][] MatchModes = [];
    public string HeldMatch = "";
    public bool MatchUnreadable;
    public string Input = "HaveGamepad";
    public string[] Modes = ["Halo3_brSlayer", "Halo3_snipers"];
    public readonly List<(string Hopper, JsonObject Attributes)> Posted = [];

    void ObserveCreate(string session, int squad)
    {
        var root = JsonNode.Parse("""{"constants":{"system":{}},"members":{"me":{"constants":{"system":{"xuid":"me"}},"properties":{"system":{"active":true,"connection":"c","subscription":{"id":"x"}}}}}}""")!;
        for (int i = 0; i < squad - 1; i++)
            root["members"]![$"reserve_{i}"] = new JsonObject { ["constants"] = new JsonObject { ["system"] = new JsonObject { ["initialize"] = true, ["xuid"] = $"friend{i}" } } };
        Queue.ObserveSessionPut(new Uri(Sessions_ + "CascadeMatchTicketSession/sessions/" + session), root.ToJsonString());
    }

    public void Match4v4()
    {
        lock (_gate)
        {
            if (!Tickets.Remove(_mcc)) return;
            Sessions[_mcc] = ("found", "m4");
            SeatIn4v4 = true;
        }
    }

    public string[] ToolboxHoppers { get { lock (_gate) return [.. Tickets.Where(t => IsToolbox(t.Key)).Select(t => t.Value).Order()]; } }

    /// <summary>The Toolbox's search in this queue finds a match.</summary>
    public void MatchIn(string hopper) => Match8v8("other", hopper);

    public void Match8v8(string host, string? hopper = null)
    {
        lock (_gate)
        {
            string session = Tickets.First(t => IsToolbox(t.Key) && (hopper is null || t.Value == hopper)).Key;
            Tickets.Remove(session);
            Sessions[session] = ("found", MatchName);
            SeatIn8v8 = true;
            _host = host;
        }
    }

    public string? Problem; // what StartIdle answered
    public int LogCount(string start) { lock (Log) return Log.Count(l => l.StartsWith(start)); }

    /// <summary>Every search the Toolbox runs reaches its give-up time without a match.</summary>
    public void ExpireToolboxSearches()
    {
        lock (_gate)
            foreach (string session in Tickets.Keys.Where(IsToolbox).ToList())
            {
                Tickets.Remove(session);
                Sessions[session] = ("expired", null);
            }
    }

    public void MccCancels()
    {
        lock (_gate) { Sessions.Remove(_mcc); Tickets.Remove(_mcc); }
        Queue.ObserveSessionPut(new Uri(Sessions_ + "CascadeMatchTicketSession/sessions/" + _mcc), LeaveBody);
    }

    public void MccReads8v8(bool hostGone) => Queue.ObserveMatchDocument(new Uri(Sessions_ + "CascadeMatchmaking/sessions/" + MatchName),
        """{"startTime":"2026-12-16T06:03:31.1Z","members":{"0":{"joinTime":"2026-12-16T06:03:39.8Z","constants":{"system":{"xuid":"me"}},"properties":{"system":{"active":true}}},"1":{"constants":{"system":{"xuid":"HOSTSEAT"}}}},"properties":{"custom":{"host_xuid":"other"}}}""".Replace("HOSTSEAT", hostGone ? "someone" : "other"));

    // The proxy only lets this through to Xbox when DualQueue says the match was a swap.
    public void MccLeaves(string match) => Queue.ObserveSessionPut(new Uri(Sessions_ + "CascadeMatchmaking/sessions/" + match), LeaveBody);

    public void MccLeaves8v8()
    {
        var uri = new Uri(Sessions_ + "CascadeMatchmaking/sessions/" + MatchName);
        if (!Queue.WasHandedOver(uri)) return;
        Queue.ObserveSessionPut(uri, LeaveBody);
        SeatIn8v8 = MccIn8v8 = false;
    }

    // MCC reads its ticket session through the proxy and acts on what it is told.
    public void MccReads()
    {
        var uri = new Uri(Sessions_ + "CascadeMatchTicketSession/sessions/" + _mcc);
        string body;
        lock (_gate)
        {
            if (_mccDone || !Sessions.TryGetValue(_mcc, out var session)) return;
            body = Document(_mcc, session);
        }
        var seen = JsonNode.Parse(Queue.RewriteSessionResponse(uri, body))!;
        string? target = (string?)seen["servers"]?["matchmaking"]?["properties"]?["system"]?["targetSessionRef"]?["name"];
        if (target is null) return;
        _mccDone = true;
        var label = seen["servers"]!["matchmaking"]!["properties"]!["custom"]!;
        (ToldQueue, ToldTicket) = ((string?)label["ticketHopperName"], (string?)label["ticketId"]);
        Queue.ObserveSessionPut(uri, LeaveBody);
        if (target == MatchName && !MccJoins8v8) return;
        if (target == MatchName) MccIn8v8 = true; else MccIn4v4 = true;
        Queue.ObserveSessionPut(new Uri(Sessions_ + "CascadeMatchmaking/sessions/" + target),
            """{"members":{"me":{"properties":{"system":{"active":true}}}}}""");
    }

    string Document(string name, (string Status, string? Target) session)
    {
        var system = new JsonObject { ["status"] = session.Status };
        if (session.Target is not null) system["targetSessionRef"] = new JsonObject { ["name"] = session.Target };
        var matchmaking = new JsonObject { ["properties"] = new JsonObject { ["system"] = system, ["custom"] = new JsonObject { ["ticketHopperName"] = _hoppers.GetValueOrDefault(name), ["ticketId"] = name } } };
        return new JsonObject { ["servers"] = new JsonObject { ["matchmaking"] = matchmaking } }.ToJsonString();
    }

    string MatchDocument() => new JsonObject
    {
        ["members"] = new JsonObject([KeyValuePair.Create("0", (JsonNode?)new JsonObject { ["constants"] = new JsonObject { ["system"] = new JsonObject { ["xuid"] = SeatIn8v8 ? "me" : "x" } } }),
            .. MatchModes.Select((modes, i) => KeyValuePair.Create($"{i + 1}", (JsonNode?)new JsonObject { ["constants"] = new JsonObject { ["custom"] = new JsonObject { ["matchmakingResult"] = new JsonObject {
                ["ticketAttrs"] = new JsonObject { ["AllowedGameModes"] = new JsonArray([.. modes.Select(m => (JsonNode)m)]) } } } } }))]),
        ["properties"] = new JsonObject { ["custom"] = new JsonObject { ["host_xuid"] = _host } },
    }.ToJsonString();

    Task<(int, string)> Send(HttpMethod method, string url, string contract, string? body, bool ifMatch, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        Interlocked.Increment(ref ToolboxCalls);
        string name = url[(url.LastIndexOf('/') + 1)..];
        if (method == HttpMethod.Delete || method == HttpMethod.Post)
            lock (_gate) SearchCalls.Add(Environment.TickCount64);
        if (method == HttpMethod.Delete)
        {
            if (name == _mcc) { var hook = BeforeDelete; BeforeDelete = null; hook?.Invoke(); }
            bool removed;
            lock (_gate) { removed = Tickets.Remove(name); if (removed) Sessions[name] = ("canceled", null); }
            if (name == _mcc && removed && CancelNotifies) _ = Task.Run(MccReads);
            return Reply(removed ? 204 : 404);
        }
        lock (_gate)
        {
            if (method == HttpMethod.Post)
            {
                if (Refuse8v8 || Refused.Contains(name)) return Reply(400, "no");
                if (Throttled-- > 0) { FirstThrottle = Environment.TickCount64; return Reply(429, """{"version":1,"currentRequests":11,"maxRequests":10,"periodInSeconds":15,"type":"burst"}"""); }
                Submitted.Add(Environment.TickCount64);
                Posted.Add((name, JsonNode.Parse(body!)!["ticketAttributes"]!.AsObject()));
                string session = (string)JsonNode.Parse(body!)!["ticketSessionRef"]!["name"]!;
                Tickets[session] = _hoppers[session] = name;
                MostTickets = Math.Max(MostTickets, Tickets.Count);
                Sessions[session] = ("searching", null);
                return Reply(200, "{}");
            }
            if (method == HttpMethod.Put)
            {
                if (body!.Contains("toolboxNudge")) { var first = BeforeNudge; BeforeNudge = null; first?.Invoke(); _ = Task.Run(MccReads); return Reply(200, "{}"); }
                if (body == LeaveBody)
                {
                    if (name == MatchName) SeatIn8v8 = false;
                    else if (name == "m4") SeatIn4v4 = false;
                    else Sessions.Remove(name);
                    return Reply(204);
                }
                if (body.Contains("subscription")) throw new InvalidOperationException("MCC would be notified about the hidden session");
                Created.Add(body);
                Sessions[name] = ("", null);
                return Reply(201, "{}");
            }
            if (url.Contains("/sessions?xuid=me&") && XboxSquad is { } listed && !SeatIn8v8)
                return Reply(200, new JsonObject { ["results"] = new JsonArray(new JsonObject { ["sessionRef"] = new JsonObject { ["templateName"] = "CascadeSquadSession", ["name"] = listed } }) }.ToJsonString());
            if (XboxSquad is { } squad && name == squad) return Reply(200, SquadDocument("55", ["me"]));
            if (url.Contains("/sessions?xuid=me&"))
            {
                JsonNode Ref(string template) => new JsonObject { ["sessionRef"] = new JsonObject { ["templateName"] = template, ["name"] = MatchName } };
                return Reply(200, new JsonObject { ["results"] = SeatIn8v8 ? new JsonArray(Ref("cascadematchmaking"), Ref("cascadesquadsession")) : new JsonArray() }.ToJsonString());
            }
            if (name == MatchName) return MatchUnreadable ? Reply(403) : Reply(200, MatchDocument());
            return Sessions.TryGetValue(name, out var found) ? Reply(200, Document(name, found)) : Reply(204);
        }
    }

    static Task<(int, string)> Reply(int code, string body = "") => Task.FromResult((code, body));

    public async Task Until(Func<bool> done)
    {
        for (int i = 0; i < 400; i++) { if (done()) return; await Task.Delay(5); }
        TimedOut = true;
    }

    public async Task Idle()
    {
        for (int last = -1; last != ToolboxCalls;) { last = ToolboxCalls; await Task.Delay(400); }
    }

    public void Dispose() { Queue.Shutdown(TimeSpan.FromSeconds(1)); Directory.Delete(_folder, true); }
}

/// <summary>MCC's matchmaking menus as seen on 2026-12-16: the preset list starts over, and Escape cancels a search and goes back.</summary>
sealed class FakeMenu(MenuPage page) : IMenuScreen
{
    public (string Name, string Queue)[] Presets = [("ANY", "4v4"), ("SLAYER", "4v4"), ("OBJECTIVE", "4v4"), ("ACTION SACK", "4v4"), ("SWAT", "4v4"), ("SNIPERS", "4v4"), ("TEAM DOUBLES", "2v2"),
        ("RUMBLE PIT", "ffa"), ("INFECTION", "infection"), ("BIG TEAM BATTLE", "8v8"), ("FIREFIGHT DOUBLES", "firefight2"), ("FIREFIGHT", "firefight4"), ("CUSTOM", "infection"), ("GRIFBALL", "4v4")];
    public string[] Playlists = ["H3 Team Slayer", "H4 Squad Battle", "Halo: Reach Invasion", "H2A Team Hardcore", "H3 Team Hardcore", "H3 Team Doubles", "HCE Hardcore Doubles"];
    static readonly string[] MainRows = ["CAMPAIGNS", "MULTIPLAYER", "CREATIVE", "FIREFIGHT", "OPTIONS & CAREER", "EXTRAS", "QUIT TO DESKTOP"];
    /// <summary>MCC asks whether to bring the party before anything is pressed, over the search or the scoreboard.</summary>
    public bool AsksFirst { set { if (value) (_popup, _askedFirst) = (PopupKind.BringParty, true); } }
    bool _askedFirst;
    public bool BackToMain; // after a game, Back from Social or Competitive Games goes to the main menu
    static readonly string[] Multiplayer = ["SOCIAL GAMES", "COMPETITIVE GAMES", "CUSTOM MULTIPLAYER", "CUSTOM GAME BROWSER"], Social = ["PLAY", "GAME PRESET", "GAME SIZE", "", ""];
    public int Preset = 12, Playlist, BlindEvery, LoseEvery, FocusFor = int.MaxValue;
    static readonly string[] Sizes = ["1v1", "2v2", "4v4", "8v8", "ffa", "infection", "firefight2", "firefight4"];
    public int CustomSize = 5;
    public MenuTicks Ticks = new(1, 1);
    public MenuTicks? Wanted;
    public double Pace = 0.02;
    public bool DownGoesFirst, EnterTicks = true, TilesReachable = true, HideRowText;
    int _column;
    (int Games, int Modes) Tiles => Sizes[CustomSize] switch { "1v1" => (6, 1), "2v2" => (6, 4), "4v4" => (6, 9), "8v8" => (6, 8), "ffa" => (6, 7), "infection" => (4, 1), "firefight2" => (2, 4), _ => (2, 5) };
    int Width(int row) => row == 3 ? Tiles.Games : Tiles.Modes;
    bool OnCustom => Presets[Preset].Name == "CUSTOM";
    public Task<MenuTicks> ReadTicksAsync() => Task.FromResult(Ticks);
    public bool Wraps = true, Cancels = true;
    public readonly List<MenuKey> Pressed = [];
    public readonly List<string> Searches = [];
    public readonly TaskCompletionSource Stopped = new();
    public string? Result;
    bool _searching = true;
    int _row = page == MenuPage.Competitive ? -1 : 0, _looks;
    MenuPage _page = page;

    string[] Rows => _page switch { MenuPage.Main => MainRows, MenuPage.Multiplayer => Multiplayer, MenuPage.Social => Social, _ => Playlists };
    public int Row { get => _row < 0 ? Playlist : _row; set => _row = value; }

    public Task<bool> PressAsync(MenuKey key, CancellationToken stop)
    {
        stop.ThrowIfCancellationRequested();
        if (Pressed.Count >= FocusFor) return Task.FromResult(false);
        Pressed.Add(key);
        if (Roster)
        {
            if (key == MenuKey.Escape) Roster = false;
            return Task.FromResult(true);
        }
        if (_popup == PopupKind.BringParty)
        {
            if (key is MenuKey.Left or MenuKey.Right && ButtonsMove) OnYes = key == MenuKey.Left;
            if (key == MenuKey.Enter && _askedFirst) (Brought, LeftBehind, _popup, _askedFirst) = (OnYes, !OnYes, PopupKind.None, false);
            else if (key == MenuKey.Enter) (Brought, LeftBehind, _popup, Asks, Row, _page) = (OnYes, !OnYes, PopupKind.None, false, _page == MenuPage.Competitive ? 1 : 0, MenuPage.Multiplayer);
            return Task.FromResult(true);
        }
        if (_popup != PopupKind.None)
        {
            if (key == MenuKey.Enter) _popup = PopupKind.None;
            return Task.FromResult(true);
        }
        if (!_searching && LoseEvery > 0 && key is not (MenuKey.Escape or MenuKey.Enter) && Pressed.Count % LoseEvery == 0) return Task.FromResult(true);
        if (_searching)
        {
            if (key == MenuKey.Escape && Cancels) { _searching = false; Stopped.TrySetResult(); }
            return Task.FromResult(true);
        }
        switch (key)
        {
            case MenuKey.Escape when Refuses: _popup = PopupKind.NotLeader; break;
            case MenuKey.Escape when Asks: _popup = PopupKind.BringParty; break;
            case MenuKey.Enter when IdleFor > 0 && (_page == MenuPage.Competitive || _page == MenuPage.Social && Row == 0): IdleFor--; _popup = PopupKind.Idling; break;
            case MenuKey.Escape when BackToMain && _page is MenuPage.Social or MenuPage.Competitive: (Row, _page) = (0, MenuPage.Main); Loading(); break;
            case MenuKey.Enter when _page == MenuPage.Main: if (Row == 1) { (_page, Row) = (MenuPage.Multiplayer, 0); Loading(); } else Searches.Add("pressed " + MainRows[Row]); break;
            case MenuKey.Escape: (Row, _page) = (_page == MenuPage.Competitive ? 1 : 0, MenuPage.Multiplayer); break;
            case MenuKey.Up: Row = Step(Row, -1, Rows.Length); break;
            case MenuKey.Down when _page == MenuPage.Social && Row >= 2:
                if (Row == 4 || !TilesReachable) break;
                Row++; _column = DownGoesFirst ? 0 : Math.Min(Row == 3 ? 0 : _column, Width(Row) - 1); break;
            case MenuKey.Down: Row = Step(Row, 1, Rows.Length); break;
            case MenuKey.Left when _page == MenuPage.Social && Row >= 3: _column = Math.Max(0, _column - 1); break;
            case MenuKey.Right when _page == MenuPage.Social && Row >= 3: _column = Math.Min(Width(Row) - 1, _column + 1); break;
            case MenuKey.Enter when _page == MenuPage.Social && Row >= 3:
                if (EnterTicks) Ticks = Row == 3 ? Ticks with { Games = Ticks.Games ^ 1 << _column } : Ticks with { Modes = Ticks.Modes ^ 1 << _column };
                break;
            case MenuKey.Left when _page == MenuPage.Social && Row == 1: Preset = Step(Preset, -1, Presets.Length); break;
            case MenuKey.Right when _page == MenuPage.Social && Row == 1: Preset = Step(Preset, 1, Presets.Length); break;
            case MenuKey.Left when _page == MenuPage.Social && Row == 2 && OnCustom: CustomSize = Step(CustomSize, -1, Sizes.Length); Ticks = default; break;
            case MenuKey.Right when _page == MenuPage.Social && Row == 2 && OnCustom: CustomSize = Step(CustomSize, 1, Sizes.Length); Ticks = default; break;
            case MenuKey.Enter when _page == MenuPage.Multiplayer: (_page, Row) = (Row == 0 ? MenuPage.Social : Row == 1 ? MenuPage.Competitive : MenuPage.Unknown, 0); break;
            case MenuKey.Enter when _page == MenuPage.Social: Searches.Add(Row == 0 ? OnCustom ? "CUSTOM " + Sizes[CustomSize] : Presets[Preset].Name : "pressed " + Social[Row]); break;
            case MenuKey.Enter: Searches.Add(Playlists[Row]); break;
        }
        return Task.FromResult(true);
    }

    int Step(int at, int by, int count) => Wraps ? (at + by + count) % count : Math.Clamp(at + by, 0, count - 1);
    bool Blind => BlindEvery > 0 && ++_looks % BlindEvery == 0;
    public bool Party, Asks, OnYes, ButtonsReadable = true, ButtonsMove = true, Brought, LeftBehind, Refuses, Roster, RosterSeen = true;
    public int FriendsBackAfter, IdleFor;
    PopupKind _popup;
    public Task<MenuPopup> ReadPopupAsync() => Task.FromResult(_popup == PopupKind.BringParty && ButtonsReadable ? new MenuPopup(_popup, OnYes, OnYes ? null : MenuKey.Left) : new MenuPopup(_popup));
    public Task<bool> IsRosterOpenAsync() => Task.FromResult(Roster && RosterSeen);
    public bool Idle { set => _searching = !value; }
    public int Scoreboard; // looks before the menu shows
    public string Highlighted => Rows[Row];
    public MenuPage Page => _page;
    public string PresetName => Presets[Preset].Name;
    /// <summary>How long MCC shows a transition without menu text when going to or from the main menu.</summary>
    public int TransitionMs;
    readonly System.Diagnostics.Stopwatch _loading = new();
    void Loading() => _loading.Restart();
    bool InTransition => _loading.IsRunning && _loading.ElapsedMilliseconds < TransitionMs;
    public Task<MenuPlace> ReadPlaceAsync() => Scoreboard-- > 0 || InTransition ? Task.FromResult(new MenuPlace(MenuPage.Unknown, "")) : Task.FromResult(_popup != PopupKind.None ? new(MenuPage.Unknown, "") : _searching && !RosterSeen || Searches.Count > 0 ? new(MenuPage.Searching, "") : Blind || _searching ? new(MenuPage.Unknown, "") : _page == MenuPage.Social && Row >= 3 ? new(_page, "") : HideRowText && Pressed.Contains(MenuKey.Down) && Row == 2 && Pressed[^1] == MenuKey.Down && CustomSize == 0 ? new(_page, "") { OnRow = true } : MenuPlace.From(_page, Rows[Row]));
    public Task<MenuReading> ReadPresetAsync() => Task.FromResult(Blind || _searching || _page != MenuPage.Social ? new("", null) : new MenuReading(Presets[Preset].Name.Replace(" ", ""), OnCustom ? Sizes[CustomSize] : Presets[Preset].Queue));
    public void Picture(string step) { }
}
