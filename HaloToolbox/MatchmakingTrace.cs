using System.Diagnostics;
using System.IO;
using System.Net;
using System.Net.Security;
using System.Net.NetworkInformation;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Win32;

namespace HaloToolbox;

/// <summary>
/// Records what a matchmaking search did on the wire, so a search that never
/// reaches a lobby can be explained from an exported log bundle alone.
/// Nothing here may throw into the proxy: every entry point swallows its errors.
/// </summary>
internal static partial class MatchmakingTrace
{
    private const long MaxFileBytes = 2_000_000;
    private const int MaxBodyChars = 700;
    private const int MaxValueChars = 900;
    private static readonly TimeSpan NoResponseAfter = TimeSpan.FromSeconds(30);

    /// <summary>Session document fields that say where and how Xbox is trying to place the player.</summary>
    private static readonly HashSet<string> SessionFacts = new(StringComparer.OrdinalIgnoreCase)
    {
        "serverMeasurements",
        "qosMeasurements",
        "measurementServerAddresses",
        "serverConnectionStringCandidates",
        "serverConnectionString",
        "matchmaking",
    };

    private static readonly object Sync = new();
    private static readonly Dictionary<ProxyCaptureEntry, DateTime> Pending = new(ReferenceEqualityComparer.Instance);
    private static readonly Dictionary<string, string> LastValues = new(StringComparer.OrdinalIgnoreCase);
    private static string _firewall = "not set by the Toolbox this session";
    private static Search? _search;
    private static int _searchNumber;
    private static DateTime _lastOrphanCancelUtc;
    private static DateTime _lastProbeUtc;
    private static int _ticketRequests;
    private static bool _squadSessionSeen;

    /// <summary>
    /// Hosts MCC must reach before it can search. The first one is the real-time
    /// service that issues the connection id every Xbox session needs; MCC talks to
    /// it over a socket the proxy never sees, so it is tested directly.
    /// </summary>
    internal static readonly string[] ProbeHosts =
    {
        "rta.xboxlive.com",
        "sessiondirectory.xboxlive.com",
        "smartmatch.xboxlive.com",
    };

    private sealed class Search
    {
        public int Number;
        public DateTime StartedUtc;
        public string Hopper = "";
        public string Ticket = "no answer seen";
        public string XboxStatus = "none seen";
        public string Measurements = "none seen";
        public string FirewallAtStart = "";
        public int FirewallChanges;
    }

    /// <summary>
    /// The "Advanced logging" box on the Network Test tab. While off, nothing is written
    /// to the trace file and no automatic service tests run.
    /// </summary>
    public static volatile bool Enabled;

    public static void Write(string category, string message)
    {
        if (!Enabled)
            return;

        try
        {
            lock (Sync)
            {
                RejoinFixPaths.EnsureRootDirectory();
                var file = new FileInfo(RejoinFixPaths.MatchmakingTraceFile);
                if (file.Exists && file.Length > MaxFileBytes)
                    File.Move(file.FullName, RejoinFixPaths.MatchmakingTracePreviousFile, true);
                File.AppendAllText(
                    file.FullName,
                    $"[{DateTimeOffset.Now:yyyy-MM-dd HH:mm:ss.fff zzz}] [{category}] {message}{Environment.NewLine}");
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
        }
    }

    // ── Toolbox state ─────────────────────────────────────────────────────────

    public static void SessionStart(string installation)
    {
        Guard(() => Write(
            "toolbox",
            $"Toolbox {VersionLabel} started. {installation}. {Environment.OSVersion.VersionString}. " +
            $"Time zone {TimeZoneInfo.Local.Id} (UTC{DateTimeOffset.Now:zzz}). {DescribeSystemProxy()}"));
        ProbeXboxServices("Toolbox start");
    }

    public static string VersionLabel =>
        $"{Updater.OwnVersion} ({(Updater.IsRelease ? "release build, updates itself" : "test build, does not update itself")})";

    public static void SetFirewall(string state, string detail)
    {
        Guard(() =>
        {
            lock (Sync)
            {
                string next = $"{state} ({detail})";
                if (string.Equals(next, _firewall, StringComparison.Ordinal))
                    return;

                _firewall = next;
                if (_search is not null)
                    _search.FirewallChanges++;
                Write("firewall", $"MCC port block (UDP 3478 and 4379) is now {next}.");
            }
        });
    }

    public static void Udp(string message) => Guard(() => Write("udp", message));

    public static void MatchFound() => Guard(() => EndSearch("a match session was captured (match found)", orphanIsExpected: true));

    /// <summary>Lines for things the Toolbox did to a request itself (blocked leave, injected session and so on).</summary>
    public static void ToolboxAction(ProxyCaptureEntry entry)
    {
        Guard(() =>
        {
            if (entry.Method.Contains('['))
                Write("toolbox", $"{entry.Method} {entry.Host}{ShortPath(entry.Path)}");
        });
    }

    // ── Proxy ─────────────────────────────────────────────────────────────────

    public static void RequestStarted(ProxyCaptureEntry entry)
    {
        if (!Enabled)
            return;

        Guard(() =>
        {
            if (!IsTraced(entry))
                return;

            lock (Sync)
            {
                SweepPending();
                // Long polls are held open by Xbox for minutes and are not failures.
                if (!entry.Path.Contains("changeNumber=", StringComparison.OrdinalIgnoreCase))
                    Pending[entry] = DateTime.UtcNow;

                // MCC signs in to PlayFab once per launch, so this marks a fresh MCC.
                if (entry.Path.Contains("/Client/LoginWithXbox", StringComparison.OrdinalIgnoreCase))
                {
                    _squadSessionSeen = false;
                    ProbeXboxServices("MCC signed in");
                }

                if (IsTicketCreate(entry))
                    BeginSearch(entry);
                else if (IsSessionDocument(entry, out string label) && !string.IsNullOrWhiteSpace(entry.RequestBody))
                    ObserveSessionDocument(entry.RequestBody, $"{label} written by MCC");
            }
        });
    }

    public static void ResponseCompleted(ProxyCaptureEntry entry)
    {
        if (!Enabled)
            return;

        Guard(() =>
        {
            lock (Sync)
            {
                string took = Pending.Remove(entry, out var started)
                    ? $" in {(DateTime.UtcNow - started).TotalMilliseconds:0} ms"
                    : "";
                SweepPending();

                bool traced = IsTraced(entry);
                bool failed = entry.StatusCode >= 400;
                if (!traced && !failed)
                    return;

                var line = new StringBuilder(
                    $"{entry.Method} {entry.Host}{ShortPath(entry.Path)} -> HTTP {entry.StatusCode}{took}");
                if (failed)
                {
                    if (entry.ResponseHeaders.TryGetValue("Retry-After", out var retryAfter))
                        line.Append($" retry-after={retryAfter}");
                    line.Append(string.IsNullOrWhiteSpace(entry.ResponseBody)
                        ? " (error body not read)"
                        : $" body: {Truncate(Mask(entry.ResponseBody), MaxBodyChars)}");
                }
                Write(failed ? "http-error" : "http", line.ToString());

                if (IsTicketCreate(entry))
                    TicketAnswered(entry);
                else if (IsSmartMatch(entry) && entry.Method.Equals("DELETE", StringComparison.OrdinalIgnoreCase))
                {
                    // Seen live 2026-12-30: MCC opens every search by deleting an all-zero
                    // ticket id, so that delete marks a search starting, not one ending.
                    if (entry.Path.Contains("/tickets/00000000-", StringComparison.OrdinalIgnoreCase))
                    {
                        Write("search", "MCC cleared its ticket slot (all-zero ticket id), which it does just before asking for a new ticket.");
                        WatchForStalledSearch();
                    }
                    else
                        EndSearch($"MCC deleted its ticket (HTTP {entry.StatusCode})", orphanIsExpected: false);
                }
                else if (IsSessionDocument(entry, out string label))
                {
                    if (label == "squad-session" && entry.StatusCode is >= 200 and < 300)
                        _squadSessionSeen = true;
                    if (entry.StatusCode is >= 200 and < 300 && !string.IsNullOrWhiteSpace(entry.ResponseBody))
                        ObserveSessionDocument(entry.ResponseBody, label, completeDocument: label == "ticket-session");
                    if (label == "ticket-session" &&
                        entry.Method.Equals("PUT", StringComparison.OrdinalIgnoreCase) &&
                        IsMemberLeave(entry.RequestBody))
                    {
                        // MCC leaves the ticket session both when it gives up and once Xbox has found a match.
                        bool found = string.Equals(_search?.XboxStatus, "found", StringComparison.OrdinalIgnoreCase);
                        EndSearch(
                            found
                                ? $"Xbox found a match, then MCC left its ticket session (HTTP {entry.StatusCode})"
                                : $"MCC left its ticket session without a match (HTTP {entry.StatusCode})",
                            orphanIsExpected: false);
                    }
                }
                else if (entry.Host.EndsWith("playfabapi.com", StringComparison.OrdinalIgnoreCase) &&
                         !string.IsNullOrWhiteSpace(entry.ResponseBody))
                {
                    var regions = RegionRegex().Matches(entry.ResponseBody)
                        .Select(m => m.Groups[1].Value)
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .Take(40)
                        .ToArray();
                    if (regions.Length > 0)
                        LogIfChanged("playfab", $"regions named in {ShortPath(entry.Path)}", string.Join(", ", regions));
                }
            }
        });
    }

    private static void BeginSearch(ProxyCaptureEntry entry)
    {
        var segments = entry.Path.Split('?')[0].Split('/', StringSplitOptions.RemoveEmptyEntries);
        int hopperIndex = Array.FindIndex(segments, x => x.Equals("hoppers", StringComparison.OrdinalIgnoreCase));
        string hopper = hopperIndex >= 0 && hopperIndex + 1 < segments.Length
            ? Uri.UnescapeDataString(segments[hopperIndex + 1])
            : "?";

        LastValues.Clear();
        _ticketRequests++;
        _search = new Search
        {
            Number = ++_searchNumber,
            StartedUtc = DateTime.UtcNow,
            Hopper = hopper,
            FirewallAtStart = _firewall,
        };

        Write(
            "search",
            $"#{_search.Number} started: MCC asked Xbox for a ticket in {hopper}. {DescribeTicketRequest(entry.RequestBody)} " +
            $"MCC port block: {_firewall}.");
    }

    private static void TicketAnswered(ProxyCaptureEntry entry)
    {
        if (_search is null)
            return;

        if (entry.StatusCode is >= 200 and < 300)
        {
            string wait = "";
            try
            {
                using var doc = JsonDocument.Parse(entry.ResponseBody);
                if (doc.RootElement.TryGetProperty("waitTime", out var waitTime))
                    wait = $", estimated wait {waitTime} s";
            }
            catch (JsonException)
            {
            }

            _search.Ticket = $"accepted by Xbox{wait}";
            Write("search", $"#{_search.Number} ticket accepted by Xbox (HTTP {entry.StatusCode}{wait}).");
            return;
        }

        _search.Ticket = $"REJECTED by Xbox with HTTP {entry.StatusCode}";
        Write(
            "search",
            $"#{_search.Number} ticket REJECTED by Xbox: HTTP {entry.StatusCode} " +
            $"{Truncate(Mask(entry.ResponseBody), MaxBodyChars)}");
    }

    private static void EndSearch(string reason, bool orphanIsExpected)
    {
        lock (Sync)
        {
            if (_search is null)
            {
                // MCC both deletes the ticket and leaves the ticket session; report the pair once.
                if (orphanIsExpected || DateTime.UtcNow - _lastOrphanCancelUtc < TimeSpan.FromSeconds(10))
                    return;

                _lastOrphanCancelUtc = DateTime.UtcNow;
                Write(
                    "search",
                    $"A search ended ({reason}), but the proxy never saw MCC ask Xbox for a ticket. " +
                    "Either MCC never sent one, or the request did not pass through the Toolbox proxy.");
                return;
            }

            var search = _search;
            _search = null;
            Write(
                "search",
                $"#{search.Number} ended after {(DateTime.UtcNow - search.StartedUtc).TotalSeconds:0} s in {search.Hopper}: {reason}. " +
                $"Ticket: {search.Ticket}. Last Xbox matchmaking status: {search.XboxStatus}. " +
                $"Datacenter latencies MCC reported: {search.Measurements}. " +
                $"MCC port block at start: {search.FirewallAtStart}; at end: {_firewall}; changes during search: {search.FirewallChanges}.");
        }
    }

    /// <summary>
    /// In a search that works the ticket request follows the opening step within a
    /// second. Seen 2026-12-31: a player stuck on MCC's "checking for rejoins" had the
    /// opening step and then nothing, so say so and test the services straight away.
    /// </summary>
    private static void WatchForStalledSearch()
    {
        int requestsBefore = _ticketRequests;
        _ = Task.Run(async () =>
        {
            await Task.Delay(TimeSpan.FromSeconds(15));
            Guard(() =>
            {
                bool stalled;
                bool squadSeen;
                lock (Sync)
                {
                    stalled = _ticketRequests == requestsBefore;
                    squadSeen = _squadSessionSeen;
                }

                if (!stalled)
                    return;

                Write(
                    "search",
                    "STALLED: 15 s after MCC cleared its ticket slot it has still not asked Xbox for a ticket. " +
                    (squadSeen
                        ? "MCC did create its squad session this launch."
                        : "MCC has NOT created its squad session this launch, which it needs a real-time connection id for.") +
                    " Testing the Xbox services directly.");
                ProbeXboxServices("search stalled", force: true);
            });
        });
    }

    // ── Direct reachability ───────────────────────────────────────────────────

    /// <summary>Tests each service from this machine, not through the proxy, and writes one line per host.</summary>
    public static void ProbeXboxServices(string reason, bool force = false)
    {
        if (!Enabled)
            return;

        lock (Sync)
        {
            if (!force && DateTime.UtcNow - _lastProbeUtc < TimeSpan.FromSeconds(45))
                return;
            _lastProbeUtc = DateTime.UtcNow;
        }

        _ = Task.Run(async () =>
        {
            try
            {
                foreach (string line in await Task.WhenAll(ProbeHosts.Select(host => ProbeHostAsync(host))))
                    Write("reach", $"({reason}) {line}");
            }
            catch
            {
            }
        });
    }

    /// <summary>DNS, then a TCP connection to port 443, then a TLS handshake, each timed and each with its own limit.</summary>
    internal static async Task<string> ProbeHostAsync(string host, int port = 443)
    {
        var watch = Stopwatch.StartNew();
        IPAddress[] addresses;
        try
        {
            using var dnsLimit = new CancellationTokenSource(TimeSpan.FromSeconds(5));
            addresses = await Dns.GetHostAddressesAsync(host, dnsLimit.Token);
        }
        catch (OperationCanceledException)
        {
            return $"{host}: UNREACHABLE - name lookup timed out after 5 s.";
        }
        catch (Exception ex)
        {
            return $"{host}: UNREACHABLE - name lookup failed ({ex.GetBaseException().Message}).";
        }

        if (addresses.Length == 0)
            return $"{host}: UNREACHABLE - name lookup returned no address.";

        long dnsMs = watch.ElapsedMilliseconds;
        var target = addresses.FirstOrDefault(x => x.AddressFamily == AddressFamily.InterNetwork) ?? addresses[0];
        string resolved = string.Join(", ", addresses.Take(4).Select(x => x.ToString())) +
                          (addresses.Length > 4 ? $" (+{addresses.Length - 4} more)" : "");

        using var client = new TcpClient(target.AddressFamily);
        watch.Restart();
        try
        {
            using var connectLimit = new CancellationTokenSource(TimeSpan.FromSeconds(8));
            await client.ConnectAsync(target, port, connectLimit.Token);
        }
        catch (OperationCanceledException)
        {
            return $"{host}: UNREACHABLE - no answer from {target}:{port} in 8 s (name resolved to {resolved} in {dnsMs} ms).";
        }
        catch (Exception ex)
        {
            return $"{host}: UNREACHABLE - connection to {target}:{port} failed ({ex.GetBaseException().Message}); name resolved to {resolved}.";
        }

        long connectMs = watch.ElapsedMilliseconds;
        watch.Restart();
        try
        {
            using var tlsLimit = new CancellationTokenSource(TimeSpan.FromSeconds(8));
            using var tls = new SslStream(client.GetStream(), false, (_, _, _, _) => true);
            await tls.AuthenticateAsClientAsync(new SslClientAuthenticationOptions { TargetHost = host }, tlsLimit.Token);
        }
        catch (OperationCanceledException)
        {
            return $"{host}: UNREACHABLE - connected to {target}:{port} in {connectMs} ms but the secure handshake got no answer in 8 s.";
        }
        catch (Exception ex)
        {
            return $"{host}: UNREACHABLE - connected to {target}:{port} in {connectMs} ms but the secure handshake failed ({ex.GetBaseException().Message}).";
        }

        return $"{host}: reachable at {target}:{port} (name lookup {dnsMs} ms, connect {connectMs} ms, secure handshake {watch.ElapsedMilliseconds} ms; resolved to {resolved}).";
    }

    private static void SweepPending()
    {
        if (Pending.Count == 0)
            return;

        var now = DateTime.UtcNow;
        foreach (var (entry, started) in Pending.Where(x => now - x.Value >= NoResponseAfter).ToArray())
        {
            Pending.Remove(entry);
            Write(
                "http-error",
                $"{entry.Method} {entry.Host}{ShortPath(entry.Path)} -> NO RESPONSE seen through the proxy after " +
                $"{(now - started).TotalSeconds:0} s");
        }
    }

    // ── Session documents ─────────────────────────────────────────────────────

    private static void ObserveSessionDocument(string body, string label, bool completeDocument = false)
    {
        JsonDocument doc;
        try
        {
            doc = JsonDocument.Parse(body);
        }
        catch (JsonException)
        {
            return;
        }

        using (doc)
        {
            WalkSessionFacts(doc.RootElement, "", label, 0);

            if (doc.RootElement.ValueKind == JsonValueKind.Object &&
                doc.RootElement.TryGetProperty("servers", out var servers) &&
                servers.ValueKind == JsonValueKind.Object &&
                servers.TryGetProperty("matchmaking", out var matchmaking) &&
                TryGetPath(matchmaking, out var status, "properties", "system", "status") &&
                _search is not null)
            {
                _search.XboxStatus = status.ToString();
            }

            if (!completeDocument ||
                doc.RootElement.ValueKind != JsonValueKind.Object ||
                !doc.RootElement.TryGetProperty("members", out var members) ||
                members.ValueKind != JsonValueKind.Object)
                return;

            foreach (var member in members.EnumerateObject())
            {
                if (!TryGetPath(member.Value, out _, "properties", "system", "serverMeasurements"))
                    LogIfChanged(label, $"members.{member.Name}", "has NO serverMeasurements (no datacenter latency reported)");
            }
        }
    }

    private static void WalkSessionFacts(JsonElement element, string path, string label, int depth)
    {
        if (depth > 8 || element.ValueKind != JsonValueKind.Object)
            return;

        foreach (var property in element.EnumerateObject())
        {
            string childPath = path.Length == 0 ? property.Name : $"{path}.{property.Name}";
            if (SessionFacts.Contains(property.Name) && property.Value.ValueKind != JsonValueKind.Null)
            {
                string value = Truncate(Mask(JsonSerializer.Serialize(property.Value)), MaxValueChars);
                // Only the ticket session holds this player's own measurements; a match session lists everyone's.
                if (LogIfChanged(label, MaskPath(childPath), value) &&
                    _search is not null &&
                    label.StartsWith("ticket-session", StringComparison.Ordinal) &&
                    property.Name.Equals("serverMeasurements", StringComparison.OrdinalIgnoreCase))
                {
                    _search.Measurements = value;
                }
                continue;
            }

            WalkSessionFacts(property.Value, childPath, label, depth + 1);
        }
    }

    private static bool LogIfChanged(string category, string key, string value)
    {
        string fullKey = $"{category}|{key}";
        if (LastValues.TryGetValue(fullKey, out var last) && string.Equals(last, value, StringComparison.Ordinal))
            return false;

        if (LastValues.Count > 500)
            LastValues.Clear();
        LastValues[fullKey] = value;
        Write(category, $"{key} = {value}");
        return true;
    }

    private static bool TryGetPath(JsonElement element, out JsonElement value, params string[] names)
    {
        value = element;
        foreach (string name in names)
        {
            if (value.ValueKind != JsonValueKind.Object || !value.TryGetProperty(name, out value))
                return false;
        }
        return value.ValueKind != JsonValueKind.Null;
    }

    private static bool IsMemberLeave(string body) =>
        !string.IsNullOrWhiteSpace(body) && MemberLeaveRegex().IsMatch(body);

    // ── Classification ────────────────────────────────────────────────────────

    private static bool IsSmartMatch(ProxyCaptureEntry entry) =>
        entry.Host.EndsWith("smartmatch.xboxlive.com", StringComparison.OrdinalIgnoreCase);

    private static bool IsTicketCreate(ProxyCaptureEntry entry) =>
        IsSmartMatch(entry) &&
        entry.Method.Equals("POST", StringComparison.OrdinalIgnoreCase) &&
        entry.Path.Contains("/hoppers/", StringComparison.OrdinalIgnoreCase);

    private static bool IsSessionDocument(ProxyCaptureEntry entry, out string label)
    {
        label = "";
        if (!entry.Host.EndsWith("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase))
            return false;

        if (entry.Path.Contains("/CascadeMatchTicketSession/sessions/", StringComparison.OrdinalIgnoreCase))
            label = "ticket-session";
        else if (entry.Path.Contains("/CascadeMatchmaking/sessions/", StringComparison.OrdinalIgnoreCase))
            label = "match-session";
        else if (entry.Path.Contains("/CascadeSquadSession/sessions/", StringComparison.OrdinalIgnoreCase))
            label = "squad-session";
        return label.Length > 0;
    }

    private static bool IsTraced(ProxyCaptureEntry entry)
    {
        if (entry.Method.Contains('['))
            return false;
        if (IsSmartMatch(entry))
            return true;
        if (entry.Host.EndsWith("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase))
            return IsSessionDocument(entry, out _) || entry.Path.Contains("/handles", StringComparison.OrdinalIgnoreCase);
        // PlayFab telemetry is hundreds of lines a match and says nothing about matchmaking.
        return entry.Host.EndsWith("playfabapi.com", StringComparison.OrdinalIgnoreCase) &&
               !entry.Path.Contains("WriteTelemetryEvents", StringComparison.OrdinalIgnoreCase) &&
               !entry.Path.Contains("/Event/", StringComparison.OrdinalIgnoreCase);
    }

    private static string DescribeTicketRequest(string requestBody)
    {
        if (string.IsNullOrWhiteSpace(requestBody))
            return "Ticket request body not captured.";

        try
        {
            using var doc = JsonDocument.Parse(requestBody);
            var parts = new List<string>();
            if (doc.RootElement.TryGetProperty("giveUpDuration", out var giveUp))
                parts.Add($"giveUpDuration={giveUp}");
            if (doc.RootElement.TryGetProperty("ticketAttributes", out var attributes) &&
                attributes.ValueKind == JsonValueKind.Object)
            {
                foreach (var attribute in attributes.EnumerateObject())
                {
                    if (attribute.Name.Contains("PartyID", StringComparison.OrdinalIgnoreCase))
                        continue;

                    parts.Add(attribute.Value.ValueKind == JsonValueKind.Array && attribute.Value.GetArrayLength() > 6
                        ? $"{attribute.Name}=[{attribute.Value.GetArrayLength()} values]"
                        : $"{attribute.Name}={Truncate(Mask(JsonSerializer.Serialize(attribute.Value)), 120)}");
                }
            }
            return $"Ticket request: {string.Join(", ", parts)}.";
        }
        catch (JsonException)
        {
            return "Ticket request body was not JSON.";
        }
    }

    // ── Privacy ───────────────────────────────────────────────────────────────

    /// <summary>Removes player ids, gamertags and anything long enough to be a token. Headers are never logged at all.</summary>
    private static string Mask(string text, bool removeBlobs = true)
    {
        if (string.IsNullOrEmpty(text))
            return "";

        text = GamertagRegex().Replace(text, "$1\"<gamertag>\"");
        // Halo Waypoint puts the gamertag in the address: /users/gt(Some%20Name)/matches
        text = WaypointGamertagRegex().Replace(text, "gt(<gamertag>)");
        text = GuidRegex().Replace(text, m => m.Value[..8] + "...");
        text = LongDigitsRegex().Replace(text, "<id>");
        if (removeBlobs)
            text = BlobRegex().Replace(text, m => $"<{m.Length} chars removed>");
        return text.ReplaceLineEndings(" ");
    }

    private static string MaskPath(string path) => LongDigitsRegex().Replace(path, "<id>");

    private static string ShortPath(string path)
    {
        // A path is slashes and names, which looks like a token to the blob rule; only the query can carry one.
        int queryStart = path.IndexOf('?');
        string query = queryStart < 0 ? "" : Truncate(Mask(path[queryStart..]), 80);
        string route = queryStart < 0 ? path : path[..queryStart];
        route = ServiceConfigRegex().Replace(route, "/serviceconfigs/...");
        return Truncate(Mask(route, removeBlobs: false), 160) + query;
    }

    private static string Truncate(string text, int max) =>
        text.Length <= max ? text : $"{text[..max]}... ({text.Length} chars)";

    private static void Guard(Action action)
    {
        try { action(); }
        catch { }
    }

    [GeneratedRegex("(\"(?:gamertag|modernGamertag|uniqueModernGamertag|gt)\"\\s*:\\s*)\"[^\"]*\"", RegexOptions.IgnoreCase)]
    private static partial Regex GamertagRegex();

    [GeneratedRegex("gt\\([^)/?]*\\)", RegexOptions.IgnoreCase)]
    private static partial Regex WaypointGamertagRegex();

    [GeneratedRegex("[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}")]
    private static partial Regex GuidRegex();

    // Not preceded by a digit or a decimal point, so skill percentiles such as 0.9998962879180909 survive.
    [GeneratedRegex("(?<![\\d.])\\d{12,}")]
    private static partial Regex LongDigitsRegex();

    [GeneratedRegex("[A-Za-z0-9+/=_\\-\\.]{80,}")]
    private static partial Regex BlobRegex();

    [GeneratedRegex("/serviceconfigs/[0-9a-fA-F\\-]{36}", RegexOptions.IgnoreCase)]
    private static partial Regex ServiceConfigRegex();

    [GeneratedRegex("\"Region\"\\s*:\\s*\"([^\"]{1,40})\"", RegexOptions.IgnoreCase)]
    private static partial Regex RegionRegex();

    [GeneratedRegex("\"me\"\\s*:\\s*null")]
    private static partial Regex MemberLeaveRegex();

    // ── Environment report (for the diagnostics export) ───────────────────────

    public static string BuildEnvironmentReport(IEnumerable<string> toolboxState)
    {
        var report = new StringBuilder();
        report.AppendLine("HALO MCC TOOLBOX -- ENVIRONMENT");
        report.AppendLine($"Generated: {DateTimeOffset.Now:yyyy-MM-dd HH:mm:ss zzz}");
        report.AppendLine($"Toolbox version: {VersionLabel}");
        report.AppendLine($"Windows: {Environment.OSVersion.VersionString}");
        report.AppendLine($"Time zone: {TimeZoneInfo.Local.Id} (UTC{DateTimeOffset.Now:zzz})");
        Guard(() => report.AppendLine($"Windows region: {System.Globalization.RegionInfo.CurrentRegion.TwoLetterISORegionName}"));

        report.AppendLine();
        report.AppendLine("[TOOLBOX STATE]");
        foreach (string line in toolboxState)
            report.AppendLine(line);

        report.AppendLine();
        report.AppendLine("[SYSTEM PROXY]");
        report.AppendLine(DescribeSystemProxy());
        report.AppendLine("WinHTTP proxy:");
        report.AppendLine(RunQuietly("netsh", "winhttp show proxy"));

        report.AppendLine();
        report.AppendLine("[XBOX SERVICES, TESTED DIRECTLY AT EXPORT]");
        Guard(() =>
        {
            foreach (string line in Task.WhenAll(ProbeHosts.Select(host => ProbeHostAsync(host))).GetAwaiter().GetResult())
                report.AppendLine(line);
        });

        report.AppendLine();
        report.AppendLine("[NETWORK ADAPTERS IN USE]");
        foreach (string line in DescribeAdapters())
            report.AppendLine(line);

        return report.ToString();
    }

    /// <summary>One line per connected adapter that has an address; a VPN shows up here.</summary>
    internal static List<string> DescribeAdapters()
    {
        var lines = new List<string>();
        Guard(() =>
        {
            foreach (var adapter in NetworkInterface.GetAllNetworkInterfaces()
                         .Where(x => x.NetworkInterfaceType != NetworkInterfaceType.Loopback))
            {
                var properties = adapter.GetIPProperties();
                string addresses = string.Join(", ", properties.UnicastAddresses
                    .Where(x => x.Address.AddressFamily == AddressFamily.InterNetwork)
                    .Select(x => x.Address.ToString()));
                string gateways = string.Join(", ", properties.GatewayAddresses
                    .Where(x => x.Address.AddressFamily == AddressFamily.InterNetwork)
                    .Select(x => x.Address.ToString()));
                // Windows lists dozens of filter drivers and unplugged adapters; only a
                // connected one with an address can carry MCC's traffic (a VPN shows up here).
                if (adapter.OperationalStatus != OperationalStatus.Up || addresses.Length == 0)
                    continue;

                string dns = string.Join(", ", properties.DnsAddresses
                    .Where(x => x.AddressFamily == AddressFamily.InterNetwork)
                    .Select(x => x.ToString()));
                lines.Add(
                    $"- {adapter.Name} | {adapter.Description} | {adapter.NetworkInterfaceType} | {adapter.OperationalStatus} | " +
                    $"IPv4: {Blank(addresses)} | gateway: {Blank(gateways)} | DNS: {Blank(dns)}");
            }
        });

        return lines;
    }

    private static string Blank(string text) => string.IsNullOrWhiteSpace(text) ? "none" : text;

    /// <summary>
    /// The Toolbox only sees MCC's traffic when Windows sends it to the Toolbox proxy,
    /// so the proxy mode decides whether the trace can be complete.
    /// </summary>
    internal static string DescribeSystemProxy()
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Internet Settings");
            if (key is null)
                return "Windows proxy settings: not readable.";

            string enabled = Convert.ToInt32(key.GetValue("ProxyEnable") ?? 0) == 1 ? "on" : "off";
            string server = key.GetValue("ProxyServer") as string ?? "";
            string script = key.GetValue("AutoConfigURL") as string ?? "";

            string autoDetect = "unknown";
            using (var connections = key.OpenSubKey("Connections"))
            {
                if (connections?.GetValue("DefaultConnectionSettings") is byte[] { Length: > 8 } settings)
                    autoDetect = (settings[8] & 0x08) != 0 ? "on" : "off";
            }

            return $"Windows proxy settings: manual proxy {enabled}" +
                   (server.Length > 0 ? $" ({server})" : "") +
                   $", automatic detection {autoDetect}" +
                   (script.Length > 0 ? $", setup script {script}" : ", no setup script") + ".";
        }
        catch (Exception ex)
        {
            return $"Windows proxy settings: not readable ({ex.Message}).";
        }
    }

    internal static string RunQuietly(string fileName, string arguments)
    {
        try
        {
            using var process = Process.Start(new ProcessStartInfo(fileName, arguments)
            {
                RedirectStandardOutput = true,
                UseShellExecute = false,
                CreateNoWindow = true,
            });
            if (process is null)
                return "  (could not start)";

            var output = process.StandardOutput.ReadToEndAsync();
            if (!process.WaitForExit(4000))
            {
                try { process.Kill(); } catch { }
                return "  (timed out)";
            }

            return string.Join(
                Environment.NewLine,
                output.Result.Split('\n').Select(x => x.TrimEnd()).Where(x => x.Length > 0).Select(x => $"  {x.Trim()}"));
        }
        catch (Exception ex)
        {
            return $"  (failed: {ex.Message})";
        }
    }
}
