using System.Diagnostics;

namespace HaloToolbox;

internal enum MenuKey { Escape, Enter, Up, Down, Left, Right }

/// <summary>MCC as the player sees and controls it. Real in MccMenu, simulated in tests/DualQueueChecks.</summary>
internal interface IMenuScreen
{
    /// <summary>False when MCC is not the window in front, so nothing was pressed.</summary>
    Task<bool> PressAsync(MenuKey key, CancellationToken stop);
    Task<MenuPlace> ReadPlaceAsync();
    Task<MenuReading> ReadPresetAsync();
    Task<MenuTicks> ReadTicksAsync();
    Task<MenuPopup> ReadPopupAsync();
    /// <summary>The list of players is open over the menu. Escape closes that first.</summary>
    Task<bool> IsRosterOpenAsync();
    /// <summary>MCC's "Leaving matchmaking…" note shows: Back was taken, and the menu comes when MCC is done.</summary>
    void Picture(string step);
}

/// <summary>
/// Cancels MCC's search, walks to another queue and starts searching it. Never counts presses: it reads the screen after each one,
/// and only starts a search when the right preset or playlist is shown.
/// </summary>
internal sealed class MccMenuWalk(IMenuScreen screen, Action<string> log)
{
    // Shortened by the tests.
    internal double Pace { get; init; } = 1;
    private TimeSpan Ms(int milliseconds) => TimeSpan.FromMilliseconds(milliseconds * Pace);
    private TimeSpan MenuBack => Ms(500);
    private TimeSpan CancelWait => Ms(2500);
    private TimeSpan PageWait => Ms(2500);
    private TimeSpan LoadWait => Ms(8000); // between the main menu, Multiplayer and the games menus: a transition comes first
    private TimeSpan ReadWait => Ms(1500);
    private TimeSpan RowWait => Ms(750);
    private TimeSpan Settle => Ms(150);
    private TimeSpan Reread => Ms(40);
    private TimeSpan LookFor => Ms(7000);
    private TimeSpan TickFor => Ms(5000);
    private TimeSpan TickWait => Ms(400);
    private TimeSpan RosterWait => Ms(800);
    private TimeSpan PartyWait => Ms(4000);
    private TimeSpan StartWait => Ms(1800);
    private TimeSpan IdleWait => Ms(700);
    private const int MostPresses = 34, MostRows = 26; // about twice around each list
    internal const string NotInFront = "MCC was no longer in front";

    private readonly List<string> _trail = []; // everything read from the menus
    public string Trail => string.Join(", ", _trail);

    /// <summary>Returns null once the new search was started, or why it stopped.</summary>
    public async Task<string?> RunAsync(DualQueue.MenuPath path, Task searchStopped, CancellationToken stop)
    {
        var clock = Stopwatch.StartNew();
        if (path.AfterGame) return await AfterGameAsync(path, stop);
        screen.Picture("searching");
        // In a party MCC asks this by itself after a failed connection (seen 2026-12-19), and Escape does not get past it.
        if ((await screen.ReadPopupAsync()).Kind == PopupKind.BringParty)
        {
            log("MCC was already asking whether to bring the party along, so that is answered first.");
            if (await BringPartyAsync(stop) is { } unanswered) return Failed(unanswered);
            await Task.Delay(MenuBack, stop);
        }
        if (await screen.IsRosterOpenAsync())
        {
            log("The player list was open, so that is closed first.");
            if (!await screen.PressAsync(MenuKey.Escape, stop)) return NotInFront;
            var closing = Stopwatch.StartNew();
            while (await screen.IsRosterOpenAsync() && closing.Elapsed < RosterWait) await Task.Delay(Reread, stop);
        }
        // Escape alone cancels. If MCC asks first, that is left to the player: it can be about a penalty.
        // From the menu (the Toolbox searched while MCC waited) there is nothing to cancel.
        bool fromMenu = searchStopped.IsCompleted;
        if (!searchStopped.IsCompleted && !await screen.PressAsync(MenuKey.Escape, stop)) return NotInFront;
        if (fromMenu) log("MCC was not searching, so nothing is cancelled.");
        else if (!await StoppedAsync(searchStopped, stop))
        {
            screen.Picture("not-cancelled");
            // Still on the search screen with nothing in front of it: the first Escape only closed something else.
            if ((await screen.ReadPopupAsync()).Kind != PopupKind.None || (await WaitForAsync(p => p.Page == MenuPage.Searching, RowWait, stop)).Page != MenuPage.Searching) return "MCC did not cancel its search";
            log("MCC was still searching, so Escape is pressed once more.");
            if (!await screen.PressAsync(MenuKey.Escape, stop)) return NotInFront;
            if (!await StoppedAsync(searchStopped, stop)) return "MCC did not cancel its search";
        }
        if (!fromMenu) log($"MCC cancelled its search {clock.Elapsed.TotalSeconds:0.0} s after the first press.");
        await Task.Delay(MenuBack, stop);
        if (path.CancelOnly)
        {
            screen.Picture("at-menu");
            return null; // MCC waits at its menu; the Toolbox searches from there
        }

        bool ranked = path.Playlist.Length > 0;
        if (await OpenAsync(ranked ? MenuPage.Competitive : MenuPage.Social, path.Party, stop) is { } closed) return Failed(closed);
        log($"In the {(ranked ? "Competitive" : "Social")} Games menu {clock.Elapsed.TotalSeconds:0.0} s after the first press.");
        if (await (ranked ? MoveToAsync(MenuPage.Competitive, path.Playlist, stop) : ChoosePresetAsync(path, stop)) is { } missing) return Failed(missing);
        if (_broughtParty && await WaitForPartyAsync(path, stop) is { } missingFriends) return Failed(missingFriends);
        screen.Picture("ready");
        if (!await screen.PressAsync(MenuKey.Enter, stop)) return NotInFront;
        log($"Started the search {clock.Elapsed.TotalSeconds:0.0} s after the first press.");
        if (path.Party) return await ConfirmStartAsync(path, stop);
        await Task.Delay(Settle * 3, stop);
        screen.Picture("after-play");
        return null;
    }

    /// <summary>
    /// Back to the player's queue once a game is over. Nothing is pressed until one of the Multiplayer menus is read twice in a row, so the
    /// scoreboard, loading screens and other windows are left alone. Ends with PLAY (or the ranked playlist) highlighted, not pressed.
    /// </summary>
    private async Task<string?> AfterGameAsync(DualQueue.MenuPath path, CancellationToken stop)
    {
        screen.Picture("after-game");
        var waiting = Stopwatch.StartNew();
        var last = MenuPage.Unknown;
        while (true)
        {
            var page = (await screen.ReadPlaceAsync()).Page;
            if (page == MenuPage.Unknown && (await screen.ReadPopupAsync()).Kind == PopupKind.BringParty)
            {
                log("MCC asked whether to bring the party along before its menu showed.");
                if (await BringPartyAsync(stop) is { } unanswered) return Failed(unanswered);
                continue;
            }
            if (page is MenuPage.Main or MenuPage.Multiplayer or MenuPage.Social or MenuPage.Competitive && page == last) break;
            last = page;
            if (waiting.Elapsed >= MenuShowWait) return Failed("MCC's menu did not show after the game");
            await Task.Delay(MenuLook, stop);
        }
        log($"MCC's {last} menu showed {waiting.Elapsed.TotalSeconds:0.0} s after the game ended.");
        var clock = Stopwatch.StartNew();
        if (await screen.IsRosterOpenAsync())
        {
            log("The player list was open, so that is closed first.");
            if (!await screen.PressAsync(MenuKey.Escape, stop)) return NotInFront;
            var closing = Stopwatch.StartNew();
            while (await screen.IsRosterOpenAsync() && closing.Elapsed < RosterWait) await Task.Delay(Reread, stop);
        }
        bool ranked = path.Playlist.Length > 0;
        if (await OpenAsync(ranked ? MenuPage.Competitive : MenuPage.Social, path.Party, stop) is { } closed) return Failed(closed);
        if (await (ranked ? MoveToAsync(MenuPage.Competitive, path.Playlist, stop) : ChoosePresetAsync(path, stop)) is { } missing) return Failed(missing);
        if (_broughtParty && await WaitForPartyAsync(path, stop) is { } missingFriends) return Failed(missingFriends);
        screen.Picture("back");
        log($"Back on {(ranked ? path.Playlist : path.Queue)} {clock.Elapsed.TotalSeconds:0.0} s after the first look; no search is started here.");
        return null;
    }

    private TimeSpan MenuShowWait => Ms(75000);
    private TimeSpan MenuLook => Ms(300);

    private async Task<bool> StoppedAsync(Task searchStopped, CancellationToken stop)
    {
        await Task.WhenAny(searchStopped, Task.Delay(CancelWait, stop));
        stop.ThrowIfCancellationRequested();
        return searchStopped.IsCompleted;
    }

    private bool _broughtParty;

    /// <summary>After switching lobbies the friends follow one by one. A search started too early would leave them behind.</summary>
    private async Task<string?> WaitForPartyAsync(DualQueue.MenuPath path, CancellationToken stop)
    {
        var clock = Stopwatch.StartNew();
        while (path.PartyHere?.Invoke() == false)
        {
            if (clock.Elapsed >= PartyWait) return "the party was not back together";
            await Task.Delay(Reread, stop);
        }
        log($"The party was back together after {clock.Elapsed.TotalSeconds:0.0} s.");
        return null;
    }

    /// <summary>
    /// MCC refuses to search while a friend is idle. That can pass at any moment, so PLAY is tried again until the seat runs out,
    /// which cancels <paramref name="stop"/>.
    /// </summary>
    private async Task<string?> ConfirmStartAsync(DualQueue.MenuPath path, CancellationToken stop)
    {
        bool ranked = path.Playlist.Length > 0;
        bool told = false;
        while (true)
        {
            var popup = new MenuPopup(PopupKind.None);
            var clock = Stopwatch.StartNew();
            while (popup.Kind == PopupKind.None && clock.Elapsed < StartWait)
            {
                await Task.Delay(Reread, stop);
                if ((await screen.ReadPlaceAsync()).Page == MenuPage.Searching) break;
                popup = await screen.ReadPopupAsync();
            }
            if (!told || popup.Kind != PopupKind.Idling) screen.Picture("after-play");
            if (popup.Kind == PopupKind.NotLeader) return "you are not the party leader";
            if (popup.Kind != PopupKind.Idling) return null; // whether a search really started shows in MCC's own requests
            if (!told) log("MCC says a player in the party is idle. Trying again until the seat runs out.");
            told = true;
            if (!await screen.PressAsync(MenuKey.Enter, stop)) return NotInFront; // OK, the only button
            await Task.Delay(IdleWait, stop);
            if (await MoveToAsync(ranked ? MenuPage.Competitive : MenuPage.Social, ranked ? path.Playlist : MenuPlace.Play, stop) is { } lost) return Failed(lost);
            if (!await screen.PressAsync(MenuKey.Enter, stop)) return NotInFront;
        }
    }

    private string Failed(string problem)
    {
        screen.Picture("stopped");
        return problem;
    }

    /// <summary>Goes to Social or Competitive Games. They are side by side, both under Multiplayer.</summary>
    private async Task<string?> OpenAsync(MenuPage wanted, bool party, CancellationToken stop)
    {
        var (place, problem) = await WaitForPageAsync(p => p is not (MenuPage.Unknown or MenuPage.Searching), party, stop);
        screen.Picture("menu");
        if (problem is not null) return problem;
        if (place.Page is MenuPage.Unknown or MenuPage.Searching) return "MCC's menu could not be read";
        if (place.Page == wanted) return null;
        if (place.Page is not (MenuPage.Multiplayer or MenuPage.Main))
        {
            // Back goes to Multiplayer after a cancelled search, but to the main menu after a game: the way the player sits on Social or
            // Competitive Games while the Toolbox searches without MCC.
            if (!await screen.PressAsync(MenuKey.Escape, stop)) return NotInFront;
            (place, problem) = await WaitForPageAsync(p => p is MenuPage.Multiplayer or MenuPage.Main, party, stop, LoadWait);
            if (place.Page is not (MenuPage.Multiplayer or MenuPage.Main)) return problem ?? "the Multiplayer menu did not open";
        }
        if (place.Page == MenuPage.Main)
        {
            log("Back went to the main menu, so Multiplayer is opened from there.");
            if (await MoveToAsync(MenuPage.Main, MenuPlace.Multiplayer, stop) is { } noRow) return noRow;
            if (!await screen.PressAsync(MenuKey.Enter, stop)) return NotInFront;
            // MCC plays a transition with no menu text first; it took longer than 2.5 s in 3 of 5 walks on 2026-12-19.
            (place, problem) = await WaitForPageAsync(p => p == MenuPage.Multiplayer, party, stop, LoadWait);
            if (place.Page != MenuPage.Multiplayer) return problem ?? "the Multiplayer menu did not open from the main menu";
        }
        string row = wanted == MenuPage.Competitive ? MenuPlace.CompetitiveGames : MenuPlace.SocialGames;
        if (await MoveToAsync(MenuPage.Multiplayer, row, stop) is { } lost) return lost;
        if (!await screen.PressAsync(MenuKey.Enter, stop)) return NotInFront;
        (place, problem) = await WaitForPageAsync(p => p == wanted, party, stop, LoadWait);
        return place.Page == wanted ? null : problem ?? $"{row} did not open";
    }

    /// <summary>Waits for a menu. In a party MCC asks on the way whether to bring the others along: yes.</summary>
    private async Task<(MenuPlace Place, string? Problem)> WaitForPageAsync(Func<MenuPage, bool> done, bool party, CancellationToken stop, TimeSpan? longest = null)
    {
        var wait = longest ?? PageWait;
        if (!party) return (await WaitForAsync(p => done(p.Page), wait, stop), null);
        var clock = Stopwatch.StartNew();
        for (int asked = 0; ;)
        {
            var place = await screen.ReadPlaceAsync();
            var popup = place.Page == MenuPage.Unknown ? await screen.ReadPopupAsync() : new(PopupKind.None);
            if (popup.Kind == PopupKind.NotLeader) return (place, "you are not the party leader");
            if (popup.Kind == PopupKind.BringParty)
            {
                if (++asked > 2) return (place, "MCC kept asking whether to bring the party");
                if (await BringPartyAsync(stop) is { } problem) return (place, problem);
                clock.Restart();
                continue;
            }
            if (done(place.Page) || clock.Elapsed >= wait)
            {
                _trail.Add(place.ToString());
                return (place, null);
            }
            await Task.Delay(Reread, stop);
        }
    }

    /// <summary>Answers "Bring game session with you?" with yes. Enter is only pressed while YES is clearly the highlighted button.</summary>
    private async Task<string?> BringPartyAsync(CancellationToken stop)
    {
        await Task.Delay(Settle, stop); // it fades in
        screen.Picture("bring-party");
        for (int look = 0, pressed = 0; look < 12; look++)
        {
            var popup = await screen.ReadPopupAsync();
            if (popup.Kind != PopupKind.BringParty) return look == 0 ? null : "the question about bringing the party closed by itself";
            _trail.Add(popup.ToString());
            if (popup.OnYes)
            {
                if (!await screen.PressAsync(MenuKey.Enter, stop)) return NotInFront;
                log("MCC asked whether to bring the party along. Answered yes.");
                _broughtParty = true;
                var clock = Stopwatch.StartNew();
                while ((await screen.ReadPopupAsync()).Kind == PopupKind.BringParty && clock.Elapsed < RowWait) await Task.Delay(Reread, stop);
                return null;
            }
            // No button was readable yet, or another one is highlighted.
            if (popup.ToYes is not { } key) await Task.Delay(Reread, stop);
            else if (pressed++ >= 4) break;
            else if (!await screen.PressAsync(key, stop)) return NotInFront;
        }
        screen.Picture("no-yes");
        return "YES could not be chosen when MCC asked whether to bring the party";
    }

    /// <summary>Returns null with the right choice on screen and PLAY highlighted, or what went wrong.</summary>
    private async Task<string?> ChoosePresetAsync(DualQueue.MenuPath path, CancellationToken stop)
    {
        MenuTicks? tiles = path.Tiles is null ? null : await path.Tiles(stop);
        if (tiles is { } wanted)
        {
            var problem = await ComposeAsync(path with { Preset = "CUSTOM" }, wanted, stop);
            if (problem is null || path.Custom || problem == NotInFront) return problem;
            screen.Picture("not-ticked");
            log($"Could not tick only the chosen modes: {problem}. Using the Game Preset, so MCC can pick other modes too.");
        }
        else if (path.Custom) return "no ticked mode fits this match";

        if (await ShowPresetAsync(path, stop) is { } missing) return missing;
        return await MoveToAsync(MenuPage.Social, MenuPlace.Play, stop);
    }

    private async Task<string?> ShowPresetAsync(DualQueue.MenuPath path, CancellationToken stop)
    {
        var shown = await ReadPresetAsync(ReadWait, stop);
        _trail.Add(shown.ToString());
        if (shown.Queue is null) return "the Game Size could not be read";
        if (path.Custom ? shown.IsCustom : shown.Is(path)) return null; // MCC remembers the last preset, so it can be right already
        if (await MoveToAsync(MenuPage.Social, MenuPlace.GamePreset, stop) is { } lost) return lost;
        return await TurnToAsync(MenuPlace.GamePreset, r => path.Custom ? r.IsCustom : r.Is(path), shown.GoRight(path) ? MenuKey.Right : MenuKey.Left, stop, path.Custom ? null : path.Queue);
    }

    /// <summary>Sets up CUSTOM with this size and exactly these tiles, and highlights PLAY.</summary>
    private async Task<string?> ComposeAsync(DualQueue.MenuPath path, MenuTicks wanted, CancellationToken stop)
    {
        if (await ShowPresetAsync(path, stop) is { } missing) return missing;
        if (await MoveToAsync(MenuPage.Social, MenuPlace.GameSize, stop) is { } lost) return lost;
        // Only CUSTOM lets the size be changed. That also clears every tick.
        if ((await ReadPresetAsync(ReadWait, stop)).Queue != path.Queue &&
            await TurnToAsync(MenuPlace.GameSize, r => r.Queue == path.Queue, MenuKey.Left, stop) is { } noSize) return noSize;
        screen.Picture("custom");
        if (await TickAsync(wanted, stop) is { } problem) return problem;
        screen.Picture("ticked");
        return await MoveToAsync(MenuPage.Social, MenuPlace.Play, stop);
    }

    /// <summary>
    /// Ticks and unticks tiles until only the wanted ones are ticked. Starts on GAME SIZE, the row above the tiles. What a highlighted tile
    /// looks like is not known, so each Enter shows where the highlight is: there, one tick changed. A wrong tile is put right afterwards.
    /// </summary>
    private async Task<string?> TickAsync(MenuTicks wanted, CancellationToken stop)
    {
        var clock = Stopwatch.StartNew();
        var ticks = await ReadTicksAsync(stop);
        log($"Ticked in CUSTOM: {ticks}. Wanted: {wanted}.");
        var at = (Row: -1, Column: 0); // row -1 is GAME SIZE
        int unchanged = 0;
        while (clock.Elapsed < TickFor)
        {
            var left = ticks.Differences(wanted).ToArray();
            if (left.Length == 0)
            {
                await Task.Delay(Settle, stop);
                if (await ReadTicksAsync(stop) == wanted)
                {
                    log($"Ticked the chosen modes in {clock.Elapsed.TotalSeconds:0.0} s.");
                    // Back up to GAME SIZE; from there the rows can be read again.
                    for (; at.Row >= 0; at.Row--)
                        if (!await screen.PressAsync(MenuKey.Up, stop)) return NotInFront;
                    return null;
                }
                ticks = await ReadTicksAsync(stop);
                continue;
            }
            var next = left.MinBy(t => Math.Abs(t.Row - at.Row) * 20 + Math.Abs(t.Column - at.Column));
            while (at != next)
            {
                var key = at.Row != next.Row ? at.Row < next.Row ? MenuKey.Down : MenuKey.Up : at.Column < next.Column ? MenuKey.Right : MenuKey.Left;
                if (!await screen.PressAsync(key, stop)) return NotInFront;
                at = key switch { MenuKey.Down => (at.Row + 1, at.Column), MenuKey.Up => (at.Row - 1, at.Column), MenuKey.Right => (at.Row, at.Column + 1), _ => (at.Row, at.Column - 1) };
            }
            // Enter on PLAY would start a search, so never press it while one of the rows above the tiles is highlighted.
            // Two looks: one row can be unreadable for a moment.
            var place = await WaitForAsync(p => p.Page != MenuPage.Unknown, RowWait, stop);
            if (!place.OnRow) place = await WaitForAsync(p => p.Page != MenuPage.Unknown, RowWait, stop);
            if (place.Page != MenuPage.Social) return "the Social menu was no longer open";
            if (place.OnRow)
            {
                if (++unchanged > 3) return "the tiles could not be reached";
                if (place.Row == MenuPlace.GameSize) at = (-1, at.Column);
                else if (await MoveToAsync(MenuPage.Social, MenuPlace.GameSize, stop) is { } lost) return lost;
                else at = (-1, at.Column);
                continue;
            }
            if (!await screen.PressAsync(MenuKey.Enter, stop)) return NotInFront;
            var before = ticks;
            var waiting = Stopwatch.StartNew();
            do ticks = await ReadTicksAsync(stop);
            while (ticks == before && waiting.Elapsed < TickWait);
            if (before.OnlyChange(ticks) is { } changed)
            {
                if (changed != next) _trail.Add($"tile {changed.Row + 1}.{changed.Column + 1} instead of {next.Row + 1}.{next.Column + 1}");
                (at, unchanged) = (changed, 0);
            }
            else if (++unchanged > 2) return "Enter did not change the tick of one tile";
        }
        return "ticking took too long";
    }

    // The background moves, so two looks must agree.
    private async Task<MenuTicks> ReadTicksAsync(CancellationToken stop)
    {
        var last = await screen.ReadTicksAsync();
        for (int look = 0; look < 6; look++)
        {
            await Task.Delay(Reread, stop);
            var again = await screen.ReadTicksAsync();
            if (again == last) break;
            last = again;
        }
        return last;
    }

    /// <summary>Changes the highlighted setting until it is right. Returns null then, or what went wrong.</summary>
    /// <param name="lookAgainAt">Queue size at which a name that is too short to trust gets another look.</param>
    private async Task<string?> TurnToAsync(string setting, Func<MenuReading, bool> right, MenuKey key, CancellationToken stop, string? lookAgainAt = null)
    {
        var looking = Stopwatch.StartNew();
        MenuReading? last = null;
        int still = 0;
        for (int i = 0; i < MostPresses && looking.Elapsed < LookFor; i++)
        {
            if (!await screen.PressAsync(key, stop)) return NotInFront;
            var shown = await ReadPresetAsync(Reread * 4, stop);
            // The right size with a name too short to trust may be the right preset on a bright background.
            for (int look = 0; look < 3 && lookAgainAt is not null && shown.Queue == lookAgainAt && !right(shown) && shown.Preset.Length < 4; look++)
            {
                await Task.Delay(Reread, stop);
                shown = await ReadPresetAsync(Reread * 4, stop);
            }
            _trail.Add(shown.ToString());
            if (!right(shown))
            {
                // Nothing changed after two presses: the end of a list that does not start over.
                still = shown == last ? still + 1 : 0;
                if (still == 2) (key, still) = (key == MenuKey.Left ? MenuKey.Right : MenuKey.Left, 0);
                last = shown;
                continue;
            }
            await Task.Delay(Settle, stop); // it must still be there once the menu is at rest
            shown = await ReadPresetAsync(Reread * 4, stop);
            if (right(shown)) return null;
            _trail.Add(shown.ToString());
        }
        return $"the right {setting} was not found";
    }

    /// <summary>Moves the highlight to a row of the open menu. Returns null once it is there, or what went wrong.</summary>
    private async Task<string?> MoveToAsync(MenuPage page, string row, CancellationToken stop)
    {
        bool? up = null;
        string last = "";
        int still = 0;
        for (int i = 0; i < MostRows; i++)
        {
            var place = await WaitForAsync(p => p.Page == page && p.Row.Length > 0, RowWait, stop);
            if (place.Page != page) return $"the {page} menu was no longer open";
            if (place.Row == row)
            {
                await Task.Delay(Settle, stop);
                var again = await screen.ReadPlaceAsync();
                if (again == place) return null;
                _trail.Add(again.ToString());
                continue;
            }
            if (place.Row.Length > 0)
            {
                up ??= !place.IsAbove(row);
                // Still on the same row after two presses: the end of a list that does not start over.
                still = place.Row == last ? still + 1 : 0;
                if (still == 2) (up, still) = (!up, 0);
                last = place.Row;
            }
            if (!await screen.PressAsync(up ?? true ? MenuKey.Up : MenuKey.Down, stop)) return NotInFront;
        }
        return $"{row} was not found in the {page} menu";
    }

    // The background moves and menus fade in, so another look often helps.
    private async Task<MenuPlace> WaitForAsync(Func<MenuPlace, bool> done, TimeSpan wait, CancellationToken stop)
    {
        var clock = Stopwatch.StartNew();
        while (true)
        {
            var place = await screen.ReadPlaceAsync();
            if (done(place) || clock.Elapsed >= wait)
            {
                _trail.Add(place.ToString());
                return place;
            }
            await Task.Delay(Reread, stop);
        }
    }

    private async Task<MenuReading> ReadPresetAsync(TimeSpan wait, CancellationToken stop)
    {
        var clock = Stopwatch.StartNew();
        while (true)
        {
            var reading = await screen.ReadPresetAsync();
            if (reading.Queue is not null || clock.Elapsed >= wait) return reading;
            await Task.Delay(Reread, stop);
        }
    }
}
