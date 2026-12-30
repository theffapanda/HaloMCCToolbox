using System.Diagnostics;
using System.Net;
using System.Net.Http;
using System.Net.NetworkInformation;
using System.Net.Sockets;
using System.Text;

namespace HaloToolbox;

/// <summary>
/// The connection checks that explained why some players never reach a lobby
/// (December 2026: the Xbox real-time service was unreachable from their network
/// without a VPN). Every test connects directly from this machine, never through
/// the Toolbox proxy, and reports in plain lines the player can copy and send.
/// </summary>
internal sealed class NetworkTestRun
{
    private const string RealTimeHost = "rta.xboxlive.com";
    private const string ControlHost = "sessiondirectory.xboxlive.com";
    private const int MaxHops = 30;
    private const int SilentHopsBeforeStop = 5;

    private readonly Action<string> _report;
    private readonly StringBuilder _text = new();

    public NetworkTestRun(Action<string> report) => _report = report;

    public int Passed { get; private set; }
    public int Failed { get; private set; }

    /// <summary>Set by the services test, so the route trace can say what its result means.</summary>
    public bool? RealTimeReachable { get; private set; }

    public string Text => _text.ToString();

    public void Line(string text = "")
    {
        _text.AppendLine(text);
        _report(text);
        if (text.Length > 0)
            MatchmakingTrace.Write("nettest", text);
    }

    private void Header(string title)
    {
        if (_text.Length > 0)
            Line();
        Line($"== {title} ==");
    }

    private void Ok(string text)
    {
        Passed++;
        Line($"[ OK ] {text}");
    }

    private void Fail(string text)
    {
        Failed++;
        Line($"[FAIL] {text}");
    }

    private void Info(string text) => Line($"[INFO] {text}");

    public void Preamble()
    {
        Line($"Halo MCC Toolbox network test, {DateTimeOffset.Now:yyyy-MM-dd HH:mm:ss zzz}");
        Line($"Toolbox {MatchmakingTrace.VersionLabel}. {Environment.OSVersion.VersionString}.");
    }

    public async Task RunAllAsync(IEnumerable<string> toolboxState)
    {
        await ServicesAsync();
        await ConnectionPathAsync();
        await RouteTraceAsync();
        ProxyAndAdapters(toolboxState);
    }

    // ── 1. Xbox services ──────────────────────────────────────────────────────

    /// <summary>
    /// Name lookup, a connection to port 443 and a secure handshake for each service
    /// MCC needs before it can search, then a plain request to the real-time service
    /// to show it answers past the handshake.
    /// </summary>
    public async Task ServicesAsync()
    {
        Header("XBOX SERVICES");
        string[] results = await Task.WhenAll(MatchmakingTrace.ProbeHosts.Select(host => MatchmakingTrace.ProbeHostAsync(host)));
        for (int i = 0; i < results.Length; i++)
        {
            bool reachable = !results[i].Contains("UNREACHABLE", StringComparison.Ordinal);
            if (MatchmakingTrace.ProbeHosts[i] == RealTimeHost)
                RealTimeReachable = reachable;
            if (reachable)
                Ok(results[i]);
            else
                Fail(results[i]);
        }

        if (RealTimeReachable == true)
            await RealTimeAnswerAsync();
        else
            Info($"{RealTimeHost} gives MCC the connection id every Xbox session needs. Without it MCC cannot " +
                 "create its squad session and a search never starts (MCC sits on \"checking for rejoins\").");
    }

    private async Task RealTimeAnswerAsync()
    {
        try
        {
            using var handler = new SocketsHttpHandler
            {
                UseProxy = false,
                ConnectTimeout = TimeSpan.FromSeconds(8),
            };
            handler.SslOptions.RemoteCertificateValidationCallback = (_, _, _, _) => true;
            using var client = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(12) };
            var watch = Stopwatch.StartNew();
            using var response = await client.GetAsync($"https://{RealTimeHost}/connect", HttpCompletionOption.ResponseHeadersRead);
            // The service refuses a request that carries no sign-in; being refused is the answer wanted here.
            Ok($"{RealTimeHost}: the service answered a request in {watch.ElapsedMilliseconds} ms " +
               $"(HTTP {(int)response.StatusCode}; a refusal is expected, this test does not sign in).");
        }
        catch (Exception ex)
        {
            Fail($"{RealTimeHost}: the secure handshake worked but a request got no answer " +
                 $"({(ex is OperationCanceledException ? "timed out after 12 s" : ex.GetBaseException().Message)}).");
        }
    }

    // ── 2. Connection path ────────────────────────────────────────────────────

    /// <summary>Which adapter and address Windows uses to reach the real-time service, plus a ping.</summary>
    public async Task ConnectionPathAsync()
    {
        Header("CONNECTION PATH");
        var target = await ResolveAsync(RealTimeHost);
        if (target is null)
        {
            Fail($"{RealTimeHost}: name lookup failed, so there is no address to test.");
            return;
        }

        try
        {
            // Connecting a UDP socket sends nothing; it only asks Windows which route it would use.
            using var socket = new Socket(AddressFamily.InterNetwork, SocketType.Dgram, ProtocolType.Udp);
            socket.Connect(target, 443);
            var source = ((IPEndPoint)socket.LocalEndPoint!).Address;
            var adapter = NetworkInterface.GetAllNetworkInterfaces().FirstOrDefault(x =>
                x.GetIPProperties().UnicastAddresses.Any(a => a.Address.Equals(source)));
            if (adapter is null)
                Info($"Traffic to {RealTimeHost} ({target}) leaves from {source}; adapter not identified.");
            else
                Info($"Traffic to {RealTimeHost} ({target}) leaves through \"{adapter.Name}\" ({adapter.Description}) from {source}." +
                     (LooksLikeVpn(adapter) ? " This looks like a VPN adapter." : " This does not look like a VPN adapter."));
        }
        catch (Exception ex)
        {
            Fail($"Windows has no route to {target} ({ex.GetBaseException().Message}).");
        }

        try
        {
            using var ping = new Ping();
            var reply = await ping.SendPingAsync(target, 2000);
            Info(reply.Status == IPStatus.Success
                ? $"Ping to {target} answered in {reply.RoundtripTime} ms."
                : $"Ping to {target} got no answer ({reply.Status}). That is normal: this Xbox address ignores ping even when it works.");
        }
        catch (Exception ex)
        {
            Info($"Ping to {target} could not be sent ({ex.GetBaseException().Message}).");
        }
    }

    private static bool LooksLikeVpn(NetworkInterface adapter)
    {
        if (adapter.NetworkInterfaceType is NetworkInterfaceType.Tunnel or NetworkInterfaceType.Ppp)
            return true;

        string text = $"{adapter.Name} {adapter.Description}";
        string[] hints = { "vpn", "wireguard", "wintun", "openvpn", "tap-", "tunnel", "hotspot", "nord", "proton", "mullvad", "tailscale", "zerotier" };
        return hints.Any(hint => text.Contains(hint, StringComparison.OrdinalIgnoreCase));
    }

    // ── 3. Route trace ────────────────────────────────────────────────────────

    /// <summary>
    /// Traces the route to the real-time service and, as a control, to a second Xbox
    /// service. Neither destination answers trace probes, so the useful figure is the
    /// last hop that does, and whether the two routes go quiet at the same depth.
    /// </summary>
    public async Task RouteTraceAsync()
    {
        Header("ROUTE TRACE");
        Info("Takes about 15 seconds. Rows of * near the end are normal: Xbox addresses do not answer trace probes.");
        var traces = await Task.WhenAll(TraceAsync(RealTimeHost), TraceAsync(ControlHost));
        foreach (var trace in traces)
        {
            Line();
            foreach (string line in trace.Lines)
                Line(line);
        }

        Line();
        var realTime = traces[0];
        var control = traces[1];
        if (realTime.LastHop == 0 || control.LastHop == 0)
        {
            Info("No hop answered on at least one route, not even the local router, so the two routes cannot be compared. " +
                 "A firewall or security program may be blocking trace probes on this machine.");
            return;
        }

        string depths = $"Real-time service route: last answer at hop {realTime.LastHop} ({realTime.LastAddress}). " +
                        $"Control route: last answer at hop {control.LastHop} ({control.LastAddress}).";
        if (RealTimeReachable == false && control.LastHop >= realTime.LastHop + 3)
            Fail($"{depths} The control route carries on well past where the real-time route stops, and the real-time " +
                 $"service is unreachable: the fault is on the route after {realTime.LastAddress}, which belongs to the " +
                 "internet provider or its carrier. Report that address, the destination and port 443 to the provider.");
        else if (RealTimeReachable == false)
            Info($"{depths} Both routes go quiet at a similar depth, so the trace does not show where the real-time route breaks.");
        else
            Info($"{depths} This only matters when the real-time service is unreachable; keep it to compare with a player who cannot connect.");
    }

    private sealed record Trace(List<string> Lines, int LastHop, string LastAddress);

    private static async Task<Trace> TraceAsync(string host)
    {
        var lines = new List<string>();
        var target = await ResolveAsync(host);
        if (target is null)
        {
            lines.Add($"Route to {host}: name lookup failed.");
            return new Trace(lines, 0, "");
        }

        lines.Add($"Route to {host} ({target}):");
        int lastHop = 0;
        string lastAddress = "";
        int silent = 0;
        byte[] payload = new byte[32];
        using var ping = new Ping();
        for (int hop = 1; hop <= MaxHops; hop++)
        {
            PingReply? reply = null;
            long elapsed = 0;
            // Routers often drop the odd probe, so each hop gets a second try before it counts as silent.
            for (int attempt = 0; attempt < 2; attempt++)
            {
                var watch = Stopwatch.StartNew();
                try
                {
                    reply = await ping.SendPingAsync(target, 1000, payload, new PingOptions(hop, true));
                }
                catch (Exception ex) when (ex is PingException or InvalidOperationException or SocketException)
                {
                    lines.Add($"  {hop,2}  probe could not be sent ({ex.GetBaseException().Message})");
                    return new Trace(lines, lastHop, lastAddress);
                }

                elapsed = watch.ElapsedMilliseconds;
                if (reply.Status is IPStatus.TtlExpired or IPStatus.Success)
                    break;
                reply = null;
            }

            if (reply is null)
            {
                lines.Add($"  {hop,2}  *");
                if (++silent >= SilentHopsBeforeStop)
                {
                    lines.Add($"      stopped after {SilentHopsBeforeStop} silent hops in a row");
                    break;
                }
                continue;
            }

            silent = 0;
            lastHop = hop;
            lastAddress = reply.Address.ToString();
            lines.Add($"  {hop,2}  {(elapsed < 1 ? "<1" : elapsed.ToString()),4} ms  {reply.Address}");
            if (reply.Status == IPStatus.Success)
            {
                lines.Add("      destination answered");
                break;
            }
        }

        return new Trace(lines, lastHop, lastAddress);
    }

    // ── 4. Proxy and adapters ─────────────────────────────────────────────────

    /// <summary>What can reroute or hide MCC's traffic: Toolbox state, Windows proxy settings and the adapters in use.</summary>
    public void ProxyAndAdapters(IEnumerable<string> toolboxState)
    {
        Header("PROXY AND ADAPTERS");
        foreach (string line in toolboxState)
            Info(line);
        Info(MatchmakingTrace.DescribeSystemProxy());
        Info("WinHTTP proxy:");
        foreach (string line in MatchmakingTrace.RunQuietly("netsh", "winhttp show proxy").Split('\n', StringSplitOptions.RemoveEmptyEntries))
            Line($"       {line.Trim()}");
        Info("Network adapters in use:");
        foreach (string line in MatchmakingTrace.DescribeAdapters())
            Line($"       {line}");
    }

    private static async Task<IPAddress?> ResolveAsync(string host)
    {
        try
        {
            using var limit = new CancellationTokenSource(TimeSpan.FromSeconds(5));
            var addresses = await Dns.GetHostAddressesAsync(host, AddressFamily.InterNetwork, limit.Token);
            return addresses.FirstOrDefault();
        }
        catch
        {
            return null;
        }
    }
}
