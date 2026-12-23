using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Resources;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace HaloToolbox;

internal sealed class ObsOverlayServer : IDisposable
{
    private const int Port = 19998;
    private const string OverlayVersion = "selected-styles-v21";
    private static readonly ResourceManager AppResources =
        new("HaloMCCToolbox.g", typeof(ObsOverlayServer).Assembly);
    private readonly object _sync = new();
    private readonly JsonSerializerOptions _jsonOptions = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    private TcpListener? _listener;
    private CancellationTokenSource? _cts;
    private Task? _listenTask;
    private ObsOverlaySnapshot _snapshot = ObsOverlaySnapshot.Empty;

    // Keep browser-source URLs stable. OverlayVersion is an implementation
    // detail exposed by /health.json, not part of a user's permanent OBS link.
    // Dynamic overlay responses already use no-cache headers.
    public string Url => $"http://127.0.0.1:{Port}/overlay/?mode=obs";
    public string GameOverlayUrl => $"http://127.0.0.1:{Port}/overlay/?mode=game";
    public string ComponentUrl(string component, string mode = "game") =>
        $"http://127.0.0.1:{Port}/overlay/?mode={mode}&component={component}";
    public bool IsRunning => _listener is not null && _cts is { IsCancellationRequested: false };

    public void Start()
    {
        if (IsRunning)
            return;

        var cts = new CancellationTokenSource();
        var listener = new TcpListener(IPAddress.Loopback, Port);
        try
        {
            listener.Start();
            _cts = cts;
            _listener = listener;
            _listenTask = Task.Run(() => ListenLoopAsync(listener, cts.Token));
        }
        catch
        {
            listener.Stop();
            cts.Dispose();
            throw;
        }
    }

    public void Stop()
    {
        try { _cts?.Cancel(); } catch { }
        try { _listener?.Stop(); } catch { }
        _listener = null;
        _cts?.Dispose();
        _cts = null;
        _listenTask = null;
    }

    public void Update(ObsOverlaySnapshot snapshot)
    {
        lock (_sync)
        {
            _snapshot = snapshot;
        }
    }

    public void Dispose() => Stop();

    private async Task ListenLoopAsync(TcpListener listener, CancellationToken token)
    {
        while (!token.IsCancellationRequested)
        {
            TcpClient client;
            try
            {
                client = await listener.AcceptTcpClientAsync(token);
            }
            catch (OperationCanceledException)
            {
                return;
            }
            catch (SocketException) when (token.IsCancellationRequested)
            {
                return;
            }
            catch when (!token.IsCancellationRequested)
            {
                continue;
            }

            _ = HandleRequestAsync(client, token);
        }
    }

    private async Task HandleRequestAsync(TcpClient client, CancellationToken token)
    {
        using (client)
        {
            try
            {
                client.NoDelay = true;
                await using NetworkStream stream = client.GetStream();
                using var reader = new StreamReader(
                    stream,
                    Encoding.ASCII,
                    detectEncodingFromByteOrderMarks: false,
                    bufferSize: 4096,
                    leaveOpen: true);

                string? requestLine = await reader.ReadLineAsync(token);
                if (string.IsNullOrWhiteSpace(requestLine))
                    return;

                for (int i = 0; i < 100; i++)
                {
                    string? header = await reader.ReadLineAsync(token);
                    if (string.IsNullOrEmpty(header))
                        break;
                }

                string[] requestParts = requestLine.Split(' ', 3, StringSplitOptions.RemoveEmptyEntries);
                if (requestParts.Length < 2)
                {
                    await WriteResponseAsync(stream, 400, "Bad Request", "text/plain; charset=utf-8", Encoding.UTF8.GetBytes("Bad request"), false, token);
                    return;
                }

                bool headOnly = requestParts[0].Equals("HEAD", StringComparison.OrdinalIgnoreCase);
                if (!headOnly && !requestParts[0].Equals("GET", StringComparison.OrdinalIgnoreCase))
                {
                    await WriteResponseAsync(stream, 405, "Method Not Allowed", "text/plain; charset=utf-8", Encoding.UTF8.GetBytes("Method not allowed"), false, token, headOnly);
                    return;
                }

                Uri requestUri = Uri.TryCreate(requestParts[1], UriKind.Absolute, out var absoluteUri)
                    ? absoluteUri
                    : new Uri(new Uri($"http://127.0.0.1:{Port}"), requestParts[1]);
                string path = requestUri.AbsolutePath.TrimEnd('/');

                if (path.Length == 0 || path.Equals("/overlay", StringComparison.OrdinalIgnoreCase))
                {
                    await WriteTextAsync(stream, GetOverlayHtml(), "text/html; charset=utf-8", token, headOnly);
                    return;
                }

                if (path.Equals("/state.json", StringComparison.OrdinalIgnoreCase))
                {
                    ObsOverlaySnapshot snapshot;
                    lock (_sync)
                    {
                        snapshot = _snapshot;
                    }

                    await WriteTextAsync(
                        stream,
                        JsonSerializer.Serialize(snapshot, _jsonOptions),
                        "application/json; charset=utf-8",
                        token,
                        headOnly);
                    return;
                }

                if (path.Equals("/health.json", StringComparison.OrdinalIgnoreCase))
                {
                    await WriteTextAsync(
                        stream,
                        $"{{\"status\":\"ok\",\"version\":\"{OverlayVersion}\"}}",
                        "application/json; charset=utf-8",
                        token,
                        headOnly);
                    return;
                }

                if (path.StartsWith("/medals/", StringComparison.OrdinalIgnoreCase))
                {
                    string fileName = Path.GetFileName(path);
                    var allowed = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
                    {
                        "double-kill.png", "triple-kill.png", "overkill.png",
                        "killtacular.png", "killtrocity.png", "killimanjaro.png",
                        "killtastrophe.png", "killpocalypse.png", "killionaire.png"
                    };
                    if (allowed.Contains(fileName))
                    {
                        if (AppResources.GetObject(
                                $"resources/medals/{fileName}",
                                CultureInfo.InvariantCulture) is Stream resource)
                        {
                            using (resource)
                            {
                                await using var memory = new MemoryStream();
                                await resource.CopyToAsync(memory, token);
                                await WriteResponseAsync(stream, 200, "OK", "image/png", memory.ToArray(), true, token, headOnly);
                                return;
                            }
                        }
                    }
                }

                await WriteResponseAsync(stream, 404, "Not Found", "text/plain; charset=utf-8", Encoding.UTF8.GetBytes("Not found"), false, token, headOnly);
            }
            catch (Exception ex)
            {
                // OBS and WebView browser sources poll continuously. A client
                // disappearing between polls must not stop the listener.
                System.Diagnostics.Trace.WriteLine($"OBS overlay request failed: {ex}");
            }
        }
    }

    private static Task WriteTextAsync(
        NetworkStream stream,
        string text,
        string contentType,
        CancellationToken token,
        bool headOnly = false)
    {
        return WriteResponseAsync(
            stream,
            200,
            "OK",
            contentType,
            Encoding.UTF8.GetBytes(text),
            cacheForDay: false,
            token,
            headOnly);
    }

    private static async Task WriteResponseAsync(
        NetworkStream stream,
        int statusCode,
        string statusText,
        string contentType,
        byte[] body,
        bool cacheForDay,
        CancellationToken token,
        bool headOnly = false)
    {
        string cacheHeaders = cacheForDay
            ? "Cache-Control: public, max-age=86400\r\n"
            : "Cache-Control: no-store, no-cache, must-revalidate, max-age=0\r\nPragma: no-cache\r\nExpires: 0\r\n";
        string headers =
            $"HTTP/1.1 {statusCode} {statusText}\r\n" +
            $"Content-Type: {contentType}\r\n" +
            $"Content-Length: {body.Length.ToString(CultureInfo.InvariantCulture)}\r\n" +
            cacheHeaders +
            "Access-Control-Allow-Origin: *\r\n" +
            "X-Content-Type-Options: nosniff\r\n" +
            "Connection: close\r\n\r\n";
        byte[] headerBytes = Encoding.ASCII.GetBytes(headers);
        await stream.WriteAsync(headerBytes, token);
        if (!headOnly && body.Length > 0)
            await stream.WriteAsync(body, token);
        await stream.FlushAsync(token);
    }

    private static string GetOverlayHtml() => """
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Halo Toolbox OBS Overlay</title>
  <style>
    :root {
      color-scheme: dark;
      font-family: Consolas, "Cascadia Mono", monospace;
      background: transparent;
      --cyan: #00c8ff;
      --green: #39ff14;
      --red: #ff2d55;
      --muted: #8fb8d8;
      --text: #c8d8e8;
      --shadow: 0 2px 5px rgba(0, 0, 0, 0.95), 0 0 10px rgba(0, 0, 0, 0.75);
    }

    * { box-sizing: border-box; }
    html, body { margin: 0; width: 100%; min-height: 100%; overflow: hidden; background: transparent; }
    body { padding: 8px; }
    body.component-mode { padding: 0; }
    .overlay {
      width: 1280px;
      padding: 0;
      background: transparent;
      transform-origin: top left;
    }
    body.obs-mode .overlay { position: fixed; left: 0; top: 0; }
    .inner { display: flex; align-items: flex-start; gap: 24px; padding: 10px; background: transparent; }
    .network { width: 392px; flex: 0 0 392px; }
    .network.hidden { display: none; }
    .combined { display: grid; grid-template-columns: 268px 1px 227px; width: 496px; flex: 0 0 496px; height: 88px; }
    .combined.hidden { display: none; }
    .combined-network { padding-right: 14px; }
    .combined-divider { background: rgba(0, 200, 255, .18); }
    .combined-session { padding-left: 14px; }
    .combined-title { color: var(--cyan); font-size: 10px; font-weight: 700; line-height: 18px; text-shadow: var(--shadow); }
    .combined-session .combined-title { color: var(--muted); }
    .combined-quality { display: flex; align-items: center; justify-content: space-between; height: 26px; }
    .combined-ping { color: var(--green); font-size: 18px; font-weight: 700; text-shadow: var(--shadow); }
    .combined-loss { color: var(--text); font-size: 16px; font-weight: 700; text-shadow: var(--shadow); }
    .combined-traffic { display: flex; align-items: baseline; justify-content: space-between; height: 16px; color: var(--text); font-size: 10px; font-weight: 700; text-shadow: var(--shadow); }
    .combined-traffic .up { color: var(--green); }
    .combined-traffic .down { color: var(--cyan); }
    .combined-graph { display: block; width: 254px; height: 28px; }
    .combined-record { display: flex; align-items: center; justify-content: space-between; height: 42px; }
    .combined-wins, .combined-losses, .combined-sep { font-size: 24px; font-weight: 700; text-shadow: var(--shadow); }
    .combined-wins { color: var(--green); }
    .combined-losses { color: var(--red); }
    .combined-sep { color: #53636e; padding: 0 4px; }
    .combined-winrate-label { color: var(--muted); font-size: 9px; text-align: right; text-shadow: var(--shadow); }
    .combined-winrate { color: var(--cyan); font-size: 17px; font-weight: 700; text-align: right; text-shadow: var(--shadow); }
    .combined-kd { display: flex; align-items: center; height: 28px; color: var(--muted); font-size: 9px; font-weight: 700; text-shadow: var(--shadow); }
    .combined-kd strong { color: var(--text); font-size: 15px; margin-left: 8px; }
    .matchmaking { width: 300px; flex: 0 0 300px; padding-top: 1px; }
    .matchmaking.hidden { display: none; }
    .wait-modern { display: none; background: transparent; padding: 10px; }
    #waitPopulation { color: #8ea4b8; font-size: 10px; margin-top: 7px; }
    .matchmaking.modern .wait-classic { display: none; }
    .matchmaking.modern .wait-modern { display: block; }
    .wait-modern-header, .wait-modern-times { display: flex; justify-content: space-between; gap: 10px; }
    .wait-modern-header { color: #00c8ff; font-size: 11px; font-weight: bold; }
    #waitPlaylist { color: #71869a; font-size: 9px; font-weight: normal; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
    .wait-modern-times { margin-top: 8px; color: #71869a; font-size: 8px; }
    .wait-modern-times strong { display: block; color: #d8e6ec; font-size: 15px; }
    .wait-modern-times .elapsed { text-align: right; }
    #waitElapsed { color: #39ff14; }
    .wait-progress { height: 3px; background: #24313a; margin-top: 7px; }
    #waitProgress { height: 100%; background: #00c8ff; transform-origin: left; }
    .wait-value { color: var(--cyan); font-size: 25px; font-weight: 700; margin-top: 7px; text-shadow: var(--shadow); }
    .wait-value.warn { color: #ffb020; }
    .wait-value.long { color: var(--red); }
    .wait-detail { color: var(--muted); font-size: 12px; margin-top: 5px; text-shadow: var(--shadow); }
    .session { width: 840px; flex: 0 0 840px; padding-top: 1px; }
    .row { display: flex; align-items: baseline; justify-content: space-between; gap: 12px; }
    .label { color: var(--muted); font-size: 12px; font-weight: 700; text-shadow: var(--shadow); }
    .section-title { color: var(--cyan); font-size: 13px; font-weight: 700; text-shadow: var(--shadow); }
    .server { color: var(--muted); font-size: 13px; text-align: right; text-shadow: var(--shadow); }
    .vpn { color: var(--green); font-size: 11px; font-weight: 700; text-align: right; margin-top: 2px; text-shadow: var(--shadow); }
    .ping { color: var(--green); font-size: 26px; font-weight: 700; line-height: 1.25; text-shadow: var(--shadow); }
    .quality { display: flex; flex-direction: column; align-items: flex-end; line-height: 1.15; }
    .jitter { color: var(--green); font-size: 12px; font-weight: 700; text-align: right; text-shadow: var(--shadow); }
    .loss { color: var(--text); font-size: 21px; font-weight: 700; text-shadow: var(--shadow); }
    .traffic { margin-top: 8px; color: var(--text); font-size: 13px; font-weight: 700; text-shadow: var(--shadow); }
    .traffic .up { color: var(--green); }
    .traffic .down { color: var(--cyan); }
    .packets { margin-top: 4px; color: var(--muted); font-size: 12px; text-shadow: var(--shadow); }
    .graph { width: 100%; height: 34px; margin-top: 8px; }
    .firewall-status { margin-top: 4px; color: var(--muted); font-size: 10px; font-weight: 700; line-height: 1.2; text-shadow: var(--shadow); }
    .firewall-status:empty { display: none; }
    .divider { height: 1px; margin: 10px 0; background: rgba(0, 200, 255, 0.32); box-shadow: 0 1px 4px rgba(0, 0, 0, 0.95); }
    .session.hidden { display: none; }
    .record { margin-top: 8px; }
    .wins, .losses, .sep { font-size: 30px; font-weight: 700; text-shadow: var(--shadow); }
    .wins { color: var(--green); }
    .losses { color: var(--red); }
    .sep { color: #53636e; padding: 0 6px; }
    .winrate-label { color: var(--muted); font-size: 13px; text-align: right; text-shadow: var(--shadow); }
    .winrate { color: var(--cyan); font-size: 26px; font-weight: 700; text-align: right; text-shadow: var(--shadow); }
    .stat-box {
      margin-top: 8px;
      padding: 3px 0;
      background: transparent;
    }
    .kd-value { color: var(--text); font-size: 20px; font-weight: 700; margin-left: 10px; text-shadow: var(--shadow); }
    .kills { color: var(--green); font-size: 16px; font-weight: 700; text-shadow: var(--shadow); }
    .deaths { color: var(--red); font-size: 16px; font-weight: 700; text-shadow: var(--shadow); }
    .medals { display: grid; grid-template-columns: repeat(9, 1fr); gap: 7px; margin-top: 8px; }
    .medal { text-align: center; min-width: 0; opacity: .34; }
    .medal.earned { opacity: 1; }
    .medal img { width: 40px; height: 40px; object-fit: contain; display: block; margin: 0 auto 2px; }
    .medal-name { color: var(--muted); font-size: 8px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; text-shadow: var(--shadow); }
    .medal-count { color: var(--cyan); font-size: 14px; font-weight: 700; text-shadow: var(--shadow); }
    .recap { width: 840px; flex: 0 0 840px; color: var(--text); animation: recapIn .32s ease-out both; }
    .recap.hidden { display: none; }
    .recap-head { display: flex; align-items: center; justify-content: space-between; margin-bottom: 6px; }
    .recap-title { color: var(--cyan); font-size: 14px; font-weight: 700; letter-spacing: 1.5px; text-shadow: var(--shadow); }
    .recap-result { color: var(--green); font-size: 22px; font-weight: 700; text-shadow: var(--shadow); }
    .recap-result.loss { color: var(--red); }
    .recap-grid { display: grid; grid-template-columns: 1fr 1.05fr 1.55fr; gap: 14px; align-items: center; }
    .recap-block { min-width: 0; border-left: 1px solid rgba(0,200,255,.34); padding-left: 12px; }
    .recap-game { font-size: 20px; font-weight: 700; text-shadow: var(--shadow); }
    .recap-game span { color: var(--muted); font-size: 10px; font-weight: 400; }
    .recap-kd-change { color: var(--muted); font-size: 10px; margin-top: 7px; }
    .recap-kd-change strong { color: var(--cyan); font-size: 15px; }
    .recap-best { color: var(--green); font-size: 9px; margin-top: 3px; }
    .recap-feature { display: flex; align-items: center; gap: 10px; }
    .recap-feature img { width: 66px; height: 66px; object-fit: contain; }
    .recap-feature-name { color: var(--cyan); font-size: 15px; font-weight: 700; text-shadow: var(--shadow); }
    .recap-feature-detail { color: var(--muted); font-size: 9px; margin-top: 3px; }
    .recap-deltas { display: grid; grid-template-columns: 1fr 1fr; gap: 5px 10px; }
    .recap-delta { display: grid; grid-template-columns: 28px 1fr auto; align-items: center; gap: 6px; }
    .recap-delta img { width: 28px; height: 28px; object-fit: contain; }
    .recap-delta-name { color: var(--muted); font-size: 8px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    .recap-delta-count { color: var(--green); font-size: 12px; font-weight: 700; }
    .recap-progress { height: 2px; margin-top: 8px; background: rgba(0,200,255,.18); overflow: hidden; }
    .recap-progress > div { height: 100%; background: var(--cyan); transform-origin: left; }
    @keyframes recapIn { from { opacity: 0; transform: translateY(8px); } to { opacity: 1; transform: translateY(0); } }
    .network.modern { position: relative; display: grid; grid-template-columns: 150px 242px; }
    .network.modern.hidden { display: none; }
    .network.modern > .row:first-child { grid-column: 1 / -1; min-height: 28px; padding-right: 245px; }
    .network.modern .section-title { display: none; }
    .network.modern .server { color: var(--cyan); text-align: left; font-weight: bold; }
    .network.modern .vpn { text-align: left; }
    .network.modern > .row:nth-child(2) { position: absolute; right: 0; top: 0; justify-content: flex-end; gap: 16px; }
    .network.modern .quality { flex-direction: row-reverse; gap: 16px; }
    .network.modern .ping, .network.modern .loss, .network.modern .jitter { font-size: 14px; color: #e7f5ff; }
    .network.modern .traffic { flex-direction: column; justify-content: center; gap: 7px; font-size: 12px; }
    .network.modern .packets { display: none; }
    .network.modern .graph { height: 54px; }
    .network.modern .firewall-status { grid-column: 1 / -1; }
    .session.modern { width: 320px; flex-basis: 320px; color: #e7f5ff; }
    .session-modern { display: none; }
    .session.modern > :not(.session-modern) { display: none; }
    .session.modern .session-modern { display: block; width: 320px; height: 135px; }
    .modern-record { margin-top: 12px; font-size: 20px; font-weight: 600; }
    .modern-record span + span { margin-left: 14px; }
    .modern-detail { margin-top: 2px; color: #8ea4b8; font-size: 12px; }
    .modern-kd { margin-top: 10px; font-size: 18px; font-weight: 600; }
  </style>
</head>
<body>
  <main class="overlay">
    <div class="inner">
      <section id="combined" class="combined hidden">
        <div class="combined-network">
          <div class="combined-title">NETWORK</div>
          <div class="combined-quality">
            <div id="combinedPing" class="combined-ping"></div>
            <div id="combinedLoss" class="combined-loss"></div>
          </div>
          <div class="combined-traffic">
            <div><span class="up">UP</span> <span id="combinedUp"></span></div>
            <div><span class="down">DOWN</span> <span id="combinedDown"></span></div>
          </div>
          <svg class="combined-graph" viewBox="0 0 254 28" preserveAspectRatio="none">
            <line x1="0" y1="9" x2="254" y2="9" stroke="rgba(0,200,255,.14)" />
            <line x1="0" y1="21" x2="254" y2="21" stroke="rgba(0,200,255,.14)" />
            <polyline id="combinedGraphGlow" points="" fill="none" stroke="rgba(0,200,255,.32)" stroke-width="5" stroke-linejoin="round" />
            <polyline id="combinedGraphLine" points="" fill="none" stroke="#39ff14" stroke-width="2" stroke-linejoin="round" />
          </svg>
        </div>
        <div class="combined-divider"></div>
        <div class="combined-session">
          <div class="combined-title">SESSION</div>
          <div class="combined-record">
            <div><span id="combinedWins" class="combined-wins">0W</span><span class="combined-sep">-</span><span id="combinedLosses" class="combined-losses"></span></div>
            <div><div class="combined-winrate-label">WIN RATE</div><div id="combinedWinRate" class="combined-winrate">--</div></div>
          </div>
          <div class="combined-kd">K/D <strong id="combinedKd">0.00</strong></div>
        </div>
      </section>

      <div id="network" class="network">
        <div class="row">
          <div class="section-title">NETWORK</div>
          <div>
            <div id="server" class="server">SERVER: --</div>
            <div id="vpn" class="vpn blank"></div>
          </div>
        </div>
        <div class="row">
          <div id="ping" class="ping">Ping: -- ms</div>
          <div class="quality">
            <div id="loss" class="loss">Loss: --%</div>
            <div id="jitter" class="jitter">Jitter: -- ms</div>
          </div>
        </div>
        <div class="row traffic">
          <div><span class="up">UP</span> <span id="up">--</span></div>
          <div><span class="down">DOWN</span> <span id="down">--</span></div>
        </div>
        <div class="row packets">
          <div id="upPackets">-- packets/s</div>
          <div id="downPackets">-- packets/s</div>
        </div>
        <svg class="graph" viewBox="0 0 352 34" preserveAspectRatio="none">
          <line x1="0" y1="10" x2="352" y2="10" stroke="rgba(0,200,255,.14)" />
          <line x1="0" y1="24" x2="352" y2="24" stroke="rgba(0,200,255,.14)" />
          <polyline id="graphGlow" points="" fill="none" stroke="rgba(0,200,255,.32)" stroke-width="6" stroke-linejoin="round" />
          <polyline id="graphLine" points="" fill="none" stroke="#39ff14" stroke-width="2.4" stroke-linejoin="round" />
        </svg>
        <div id="firewallStatus" class="firewall-status"></div>
      </div>

      <section id="matchmaking" class="matchmaking hidden">
        <div class="wait-classic">
        <div class="row">
          <div class="section-title">MATCHMAKING</div>
          <div class="label">ESTIMATE</div>
        </div>
        <div id="waitValue" class="wait-value">EST. WAIT --</div>
        <div id="waitDetail" class="wait-detail"></div>
        </div>
        <div class="wait-modern">
          <div class="wait-modern-header"><span>SEARCHING</span><span id="waitPlaylist"></span></div>
          <div class="wait-modern-times"><div>ESTIMATED<strong id="waitEstimate">0:00</strong></div><div class="elapsed">ELAPSED<strong id="waitElapsed">0:00</strong></div></div>
          <div class="wait-progress"><div id="waitProgress"></div></div>
          <div id="waitPopulation"></div>
        </div>
      </section>

      <section id="session" class="session">
        <div class="session-modern">
          <div class="section-title">SESSION</div>
          <div class="modern-record"><span id="modernWins">0W</span><span id="modernLosses">0L</span></div>
          <div id="modernGames" class="modern-detail">0 games</div>
          <div id="modernKd" class="modern-kd">0.00 K/D</div>
          <div id="modernKillsDeaths" class="modern-detail">0 Kills · 0 Deaths</div>
          <div id="modernBestSpree" class="modern-detail">Best Spree 0</div>
        </div>
        <div class="row">
          <div class="label">SESSION</div>
          <div id="games" class="label">0 games</div>
        </div>
        <div class="row record">
          <div><span id="wins" class="wins">0W</span><span class="sep">-</span><span id="losses" class="losses">0L</span></div>
          <div><div class="winrate-label">WIN RATE</div><div id="winRate" class="winrate">0%</div></div>
        </div>
        <div class="stat-box row">
          <div><span class="label">K/D</span><span id="kd" class="kd-value">0.00</span></div>
          <div id="kills" class="kills">0 Kills</div>
          <div id="deaths" class="deaths">0 Deaths</div>
        </div>
        <div id="medals" class="medals">
          <div class="medal" data-field="doubleKills"><img src="/medals/double-kill.png"><div class="medal-name">DOUBLE</div><div class="medal-count">×0</div></div>
          <div class="medal" data-field="tripleKills"><img src="/medals/triple-kill.png"><div class="medal-name">TRIPLE</div><div class="medal-count">×0</div></div>
          <div class="medal" data-field="overkills"><img src="/medals/overkill.png"><div class="medal-name">OVERKILL</div><div class="medal-count">×0</div></div>
          <div class="medal" data-field="killtaculars"><img src="/medals/killtacular.png"><div class="medal-name">KILLTACULAR</div><div class="medal-count">×0</div></div>
          <div class="medal" data-field="killtrocities"><img src="/medals/killtrocity.png"><div class="medal-name">KILLTROCITY</div><div class="medal-count">×0</div></div>
          <div class="medal" data-field="killimanjaros"><img src="/medals/killimanjaro.png"><div class="medal-name">KILLIMANJARO</div><div class="medal-count">×0</div></div>
          <div class="medal" data-field="killtastrophes"><img src="/medals/killtastrophe.png"><div class="medal-name">KILLTASTROPHE</div><div class="medal-count">×0</div></div>
          <div class="medal" data-field="killpocalypses"><img src="/medals/killpocalypse.png"><div class="medal-name">KILLPOCALYPSE</div><div class="medal-count">×0</div></div>
          <div class="medal" data-field="killionaires"><img src="/medals/killionaire.png"><div class="medal-name">KILLIONAIRE</div><div class="medal-count">×0</div></div>
        </div>
      </section>

      <section id="recap" class="recap hidden">
        <div class="recap-head">
          <div class="recap-title">POST-GAME RECAP</div>
          <div id="recapResult" class="recap-result">VICTORY</div>
        </div>
        <div class="recap-grid">
          <div class="recap-block">
            <div id="recapGame" class="recap-game">0 KILLS &nbsp; 0 DEATHS &nbsp; 0.00 K/D</div>
            <div class="recap-kd-change">SESSION K/D &nbsp; <strong id="recapKd">0.00 → 0.00</strong></div>
            <div id="recapBest" class="recap-best"></div>
          </div>
          <div class="recap-block recap-feature">
            <img id="recapFeatureIcon" src="/medals/double-kill.png">
            <div><div id="recapFeatureName" class="recap-feature-name">SESSION UPDATE</div><div id="recapFeatureDetail" class="recap-feature-detail"></div></div>
          </div>
          <div id="recapDeltas" class="recap-block recap-deltas"></div>
        </div>
        <div class="recap-progress"><div id="recapProgress"></div></div>
      </section>
    </div>
  </main>

  <script>
    const $ = id => document.getElementById(id);
    const set = (id, value) => {
      const next = value || "--";
      if ($(id).textContent !== next) $(id).textContent = next;
    };
    const setBlankable = (id, value) => {
      const next = value || "";
      if ($(id).textContent !== next) $(id).textContent = next;
    };
    const params = new URLSearchParams(window.location.search);
    const isObsMode = params.get("mode") === "obs";
    const component = params.get("component") || "all";
    const urlScale = Math.max(0.25, Math.min(4, Number(params.get("scale")) || 1));
    document.body.classList.toggle("obs-mode", isObsMode);
    document.body.classList.toggle("component-mode", component !== "all");
    const componentSize = {
      network: [430, 164],
      combined: [516, 110],
      wait: [360, 112],
      session: [920, 230],
      all: [1280, 150]
    }[component] || [1280, 150];
    let BASE_WIDTH = componentSize[0];
    let BASE_HEIGHT = componentSize[1];
    let lastPlacementKey = "";
    let lastOverlayData = null;
    const componentOverlay = document.querySelector(".overlay");
    componentOverlay.style.width = `${BASE_WIDTH}px`;
    componentOverlay.style.minHeight = `${BASE_HEIGHT}px`;

    // The full OBS source composes the same independently positioned sources.
    const composite = isObsMode && component === "all";
    if (composite) {
      componentOverlay.style.display = "none";
      for (const name of ["network", "wait", "session", "combined"]) {
        const frame = document.createElement("iframe");
        frame.src = `/overlay/?mode=obs&component=${name}&scale=${urlScale}`;
        frame.title = name;
        frame.style.cssText = "position:fixed;inset:0;width:100%;height:100%;border:0;background:transparent;pointer-events:none";
        document.body.appendChild(frame);
      }
    }

    function formatKb(value) {
      if (value === null || value === undefined) return "--";
      if (value >= 1024) return (value / 1024).toFixed(1) + " MB/s";
      return value.toFixed(value >= 10 ? 0 : 1) + " KB/s";
    }

    function graphPoints(history) {
      if (!history || history.length < 2) return "";
      const max = Math.max(80, ...history.filter(x => x !== null).map(Number));
      const step = 352 / Math.max(1, history.length - 1);
      return history.map((v, i) => {
        const value = v === null ? max : Number(v);
        const y = 30 - Math.max(0, Math.min(1, value / max)) * 26;
        return `${(i * step).toFixed(1)},${y.toFixed(1)}`;
      }).join(" ");
    }

    function combinedGraphPoints(history) {
      if (!history || history.length < 2) return "";
      const max = Math.max(80, ...history.filter(x => x !== null).map(Number));
      const step = 254 / Math.max(1, history.length - 1);
      return history.map((v, i) => {
        const value = v === null ? max : Number(v);
        const y = 26 - Math.max(0, Math.min(1, value / max)) * 22;
        return `${(i * step).toFixed(1)},${y.toFixed(1)}`;
      }).join(" ");
    }

    function medalFile(name) {
      const files = {
        "Double Kill": "double-kill.png", "Triple Kill": "triple-kill.png",
        "Overkill": "overkill.png", "Killtacular": "killtacular.png",
        "Killtrocity": "killtrocity.png", "Killimanjaro": "killimanjaro.png",
        "Killtastrophe": "killtastrophe.png", "Killpocalypse": "killpocalypse.png",
        "Killionaire": "killionaire.png"
      };
      return files[name] || "double-kill.png";
    }

    function applyPlacement(data) {
      const overlay = document.querySelector(".overlay");
      if (!overlay) return;

      const componentPlacement = data.overlayPlacements?.[component];
      const placement = component !== "all" && componentPlacement
        ? componentPlacement
        : {
            leftRatio: data.overlayLeftRatio,
            topRatio: data.overlayTopRatio,
            widthRatio: data.overlayWidthRatio,
            heightRatio: data.overlayHeightRatio
          };

      const contentHeight = Math.max(BASE_HEIGHT, overlay.scrollHeight);
      const placementKey = isObsMode
        ? `${component}|obs|${urlScale}|${window.innerWidth}|${window.innerHeight}|${contentHeight}|${placement.leftRatio}|${placement.topRatio}|${placement.widthRatio}|${placement.heightRatio}`
        : `${component}|game|${urlScale}|${window.innerWidth}|${window.innerHeight}`;
      if (placementKey === lastPlacementKey) return;
      lastPlacementKey = placementKey;

      if (isObsMode) {
        const left = (placement.leftRatio ?? 0) * window.innerWidth;
        const top = (placement.topRatio ?? 0) * window.innerHeight;
        const width = Math.max(1, (placement.widthRatio ?? 0) * window.innerWidth);
        const height = Math.max(1, (placement.heightRatio ?? 0) * window.innerHeight);
        const widthScale = width > 1 ? width / BASE_WIDTH : 1;
        const heightScale = height > 1 ? height / contentHeight : widthScale;
        const availableHeight = Math.max(1, window.innerHeight - top - 4);
        const viewportScale = availableHeight / contentHeight;
        const scale = Math.max(0.1, Math.min(
          Math.min(widthScale, heightScale) * urlScale,
          viewportScale
        ));
        overlay.style.left = `${left}px`;
        overlay.style.top = `${top}px`;
        overlay.style.zoom = 1;
        overlay.style.transform = `scale(${scale})`;
        return;
      }

      const scale = Math.min(
        window.innerWidth / BASE_WIDTH,
        window.innerHeight / contentHeight
      );
      const fittedScale = Math.max(0.1, scale * urlScale);
      overlay.style.zoom = 1;
      overlay.style.transform = `scale(${fittedScale})`;
    }

    async function refresh() {
      try {
        const data = await fetch("/state.json", { cache: "no-store" }).then(r => r.json());
        lastOverlayData = data;
        $("network").classList.toggle("modern", !!data.networkModern);
        $("session").classList.toggle("modern", !!data.sessionModern);
        [BASE_WIDTH, BASE_HEIGHT] = component === "session" && data.sessionModern
          ? [340, 160]
          : component === "wait" && data.matchmakingWaitModern ? [360, 148] : componentSize;
        componentOverlay.style.width = `${BASE_WIDTH}px`;
        componentOverlay.style.minHeight = `${BASE_HEIGHT}px`;
        const hasPing = data.rttMs !== null && data.rttMs !== undefined;
        const hasNetwork = hasPing || data.uploadKilobytesPerSecond !== null || data.downloadKilobytesPerSecond !== null;
        const showCombined = component === "combined" && data.showCombinedOverlay;
        $("combined").classList.toggle("hidden", !showCombined);
        setBlankable("combinedPing", hasPing ? `Ping: ${data.rttMs} ms` : "");
        setBlankable("combinedLoss", hasNetwork ? `Loss: ${(data.packetLossPercent ?? 0).toFixed(0)}%` : "");
        setBlankable("combinedUp", data.uploadKilobytesPerSecond !== null && data.uploadKilobytesPerSecond !== undefined ? formatKb(data.uploadKilobytesPerSecond) : "");
        setBlankable("combinedDown", data.downloadKilobytesPerSecond !== null && data.downloadKilobytesPerSecond !== undefined ? formatKb(data.downloadKilobytesPerSecond) : "");
        const combinedPoints = combinedGraphPoints(data.rttHistoryMs);
        $("combinedGraphLine").setAttribute("points", combinedPoints);
        $("combinedGraphGlow").setAttribute("points", combinedPoints);
        const combinedGames = data.gamesPlayed ?? 0;
        set("combinedWins", `${data.wins ?? 0}W`);
        setBlankable("combinedLosses", combinedGames > 0 ? `${data.losses ?? 0}L` : "");
        set("combinedWinRate", combinedGames > 0 ? `${Math.round(((data.wins ?? 0) / combinedGames) * 100)}%` : "--");
        set("combinedKd", data.sessionKd || "0.00");
        $("network").classList.toggle("hidden", component !== "all" && component !== "network" || !data.showNetworkStats);
        setBlankable("server", data.serverLabel || "SERVER: --");
        setBlankable("vpn", data.vpnRegion ? `VPN: ${data.vpnRegion}` : "");
        setBlankable("firewallStatus", data.firewallStatus);
        $("firewallStatus").style.color = data.firewallStatusColor || "var(--muted)";
        setBlankable("ping", hasPing ? `${data.networkModern ? "PING" : "Ping:"} ${data.rttMs} ms` : "");
        const hasJitter = data.jitterMs !== null && data.jitterMs !== undefined;
        setBlankable("jitter", hasJitter ? `${data.networkModern ? "JITTER" : "Jitter:"} ${data.jitterMs.toFixed(1)} ms` : "");
        $("jitter").style.color = !hasJitter ? "" : data.jitterMs < 10 ? "var(--green)" : data.jitterMs < 20 ? "var(--cyan)" : "var(--red)";
        setBlankable("loss", hasNetwork ? `${data.networkModern ? "LOSS" : "Loss:"} ${(data.packetLossPercent ?? 0).toFixed(0)}%` : "");
        setBlankable("up", data.uploadKilobytesPerSecond !== null && data.uploadKilobytesPerSecond !== undefined ? formatKb(data.uploadKilobytesPerSecond) : "");
        setBlankable("down", data.downloadKilobytesPerSecond !== null && data.downloadKilobytesPerSecond !== undefined ? formatKb(data.downloadKilobytesPerSecond) : "");
        setBlankable("upPackets", data.uploadPacketsPerSecond !== null && data.uploadPacketsPerSecond !== undefined ? `${data.uploadPacketsPerSecond.toFixed(0)} packets/s` : "");
        setBlankable("downPackets", data.downloadPacketsPerSecond !== null && data.downloadPacketsPerSecond !== undefined ? `${data.downloadPacketsPerSecond.toFixed(0)} packets/s` : "");
        const points = graphPoints(data.rttHistoryMs);
        $("graphLine").setAttribute("points", points);
        $("graphGlow").setAttribute("points", points);

        const showWait = data.showMatchmakingWait &&
          data.matchmakingWaitSeconds !== null && data.matchmakingWaitSeconds !== undefined &&
          (!data.matchmakingExpiresAtUtc || Date.now() < Date.parse(data.matchmakingExpiresAtUtc));
        $("matchmaking").classList.toggle("hidden", (component !== "all" && component !== "wait") || !showWait);
        $("matchmaking").classList.toggle("modern", !!data.matchmakingWaitModern);
        if (showWait) {
          const estimate = Math.max(0, Number(data.matchmakingWaitSeconds));
          const elapsed = data.matchmakingStartedAtUtc
            ? Math.max(0, Math.floor((Date.now() - Date.parse(data.matchmakingStartedAtUtc)) / 1000))
            : 0;
          const formatDuration = seconds => seconds < 60 ? `${seconds} SEC` : seconds < 120 ? `~1 MIN` : `~${Math.ceil(seconds / 60)} MIN`;
          set("waitValue", `EST. WAIT ${formatDuration(estimate)}`);
          $("waitValue").classList.toggle("warn", estimate >= 30 && estimate < 90);
          $("waitValue").classList.toggle("long", estimate >= 90);
          const hasPopulation = data.matchmakingPopulation !== null && data.matchmakingPopulation !== undefined;
          const playlistName = data.matchmakingPlaylistName || "this playlist";
          const searchScope = data.matchmakingSearchScope || "all gametypes";
          const clock = seconds => `${Math.floor(seconds / 60)}:${String(seconds % 60).padStart(2, "0")}`;
          set("waitEstimate", clock(estimate));
          set("waitElapsed", clock(elapsed));
          set("waitPlaylist", data.matchmakingPlaylistName || "MATCHMAKING");
          set("waitPopulation", hasPopulation
            ? `${data.matchmakingPopulation} player${data.matchmakingPopulation === 1 ? "" : "s"} searching across ${searchScope}`
            : "Population unavailable");
          $("waitProgress").style.transform = `scaleX(${estimate > 0 ? Math.min(1, elapsed / estimate) : 1})`;
          set("waitDetail", hasPopulation
            ? `${data.matchmakingPopulation} player${data.matchmakingPopulation === 1 ? "" : "s"} searching ${playlistName} across ${searchScope} - your wait time may vary`
            : `elapsed ${Math.floor(elapsed / 60)}:${String(elapsed % 60).padStart(2, "0")}`);
          if (data.matchmakingSearchRank !== null && data.matchmakingSearchRank !== undefined) {
            const rankText = `Submitted rank ${data.matchmakingSearchRank}`;
            set("waitPopulation", rankText + " · " + $("waitPopulation").textContent);
            set("waitDetail", rankText + " · " + $("waitDetail").textContent);
          }
        }

        const sessionAllowed = (component === "session" || component === "all") && data.showSessionStats;
        // Keep the empty session on the exact same render path as a completed,
        // expired recap. Without this normalization the && expression returns
        // null (not false) until the first game creates a recap object.
        const recap = data.postGameRecap || {
          won: false,
          kills: 0,
          deaths: 0,
          gameKd: "0.00",
          previousSessionKd: "0.00",
          sessionKd: "0.00",
          bestSpree: 0,
          isNewBestSpree: false,
          featuredMedal: "\u2014",
          medalDeltas: [],
          capturedAtUtc: "1970-01-01T00:00:00Z",
          expiresAtUtc: "1970-01-01T00:00:00Z"
        };
        const showRecap = Boolean(
          sessionAllowed && !data.sessionModern && Date.now() < Date.parse(recap.expiresAtUtc));
        $("session").classList.toggle("hidden", !sessionAllowed || showRecap);
        $("recap").classList.toggle("hidden", !showRecap);
        if (showRecap) {
          set("recapResult", recap.won ? "VICTORY" : "DEFEAT");
          $("recapResult").classList.toggle("loss", !recap.won);
          set("recapGame", `${recap.kills} KILLS   ${recap.deaths} DEATHS   ${recap.gameKd} K/D`);
          set("recapKd", `${recap.previousSessionKd} \u2192 ${recap.sessionKd}`);
          setBlankable("recapBest", recap.isNewBestSpree ? `NEW SESSION BEST  \u2022  ${recap.bestSpree} KILL SPREE` : `${recap.bestSpree} KILL SPREE`);
          const featured = recap.featuredMedal && recap.featuredMedal !== "\u2014" ? recap.featuredMedal : "SESSION UPDATE";
          set("recapFeatureName", featured.toUpperCase());
          const featureSource = `/medals/${medalFile(recap.featuredMedal)}`;
          if (!$("recapFeatureIcon").src.endsWith(featureSource)) $("recapFeatureIcon").src = featureSource;
          set("recapFeatureDetail", recap.featuredMedal && recap.featuredMedal !== "\u2014" ? "HIGHEST MULTIKILL THIS GAME" : "GAME ADDED TO SESSION");
          const deltaMarkup = (recap.medalDeltas || []).map(delta => `
            <div class="recap-delta">
              <img src="/medals/${medalFile(delta.name)}">
              <div class="recap-delta-name">${delta.name.toUpperCase()}</div>
              <div class="recap-delta-count">${delta.previousCount} \u2192 ${delta.newCount}</div>
            </div>`).join("") || `<div class="recap-delta-name">NO MULTIKILLS THIS GAME</div>`;
          if ($("recapDeltas").innerHTML !== deltaMarkup) $("recapDeltas").innerHTML = deltaMarkup;
          const start = Date.parse(recap.capturedAtUtc);
          const end = Date.parse(recap.expiresAtUtc);
          const remaining = Math.max(0, Math.min(1, (end - Date.now()) / Math.max(1, end - start)));
          $("recapProgress").style.transform = `scaleX(${remaining})`;
        }
        const games = data.gamesPlayed ?? 0;
        set("modernWins", `${data.wins ?? 0}W`);
        set("modernLosses", `${data.losses ?? 0}L`);
        set("modernGames", `${games} game${games === 1 ? "" : "s"}`);
        set("modernKd", `${data.sessionKd || "0.00"} K/D`);
        set("modernKillsDeaths", `${data.kills ?? 0} Kills · ${data.deaths ?? 0} Deaths`);
        set("modernBestSpree", `Best Spree ${data.bestSpree ?? 0}`);
        set("wins", `${data.wins ?? 0}W`);
        set("losses", `${data.losses ?? 0}L`);
        set("games", `${games} game${games === 1 ? "" : "s"}`);
        set("winRate", games > 0 ? `${Math.round(((data.wins ?? 0) / games) * 100)}%` : "0%");
        set("kd", data.sessionKd || "--");
        set("kills", `${data.kills ?? 0} Kills`);
        set("deaths", `${data.deaths ?? 0} Deaths`);
        document.querySelectorAll(".medal").forEach(el => {
          const count = Number(data[el.dataset.field] ?? 0);
          el.classList.toggle("earned", count > 0);
          const countElement = el.querySelector(".medal-count");
          const countText = `\u00D7${count}`;
          if (countElement.textContent !== countText) countElement.textContent = countText;
        });
        applyPlacement(data);
      } catch {
      }
    }

    if (!composite) {
      refresh();
      setInterval(refresh, 500);
    }
    window.addEventListener("resize", () => {
      if (!lastOverlayData) return;
      lastPlacementKey = "";
      requestAnimationFrame(() => applyPlacement(lastOverlayData));
    });
  </script>
</body>
</html>
""";
}

internal sealed record ObsOverlaySnapshot(
    bool ShowSessionStats,
    bool ShowNetworkStats,
    bool NetworkModern,
    bool SessionModern,
    bool ShowCombinedOverlay,
    bool ShowMatchmakingWait,
    int? MatchmakingWaitSeconds,
    bool MatchmakingWaitModern,
    int? MatchmakingPopulation,
    string MatchmakingPlaylistName,
    string MatchmakingSearchScope,
    DateTimeOffset? MatchmakingStartedAtUtc,
    DateTimeOffset? MatchmakingExpiresAtUtc,
    string ServerLabel,
    string VpnRegion,
    string FirewallStatus,
    string FirewallStatusColor,
    int? RttMs,
    double? JitterMs,
    double PacketLossPercent,
    IReadOnlyList<int?> RttHistoryMs,
    double? UploadKilobytesPerSecond,
    double? DownloadKilobytesPerSecond,
    double? UploadPacketsPerSecond,
    double? DownloadPacketsPerSecond,
    int Wins,
    int Losses,
    int GamesPlayed,
    long Kills,
    long Deaths,
    string SessionKd,
    ObsPostGameRecap? PostGameRecap,
    int BestSpree,
    int DoubleKills,
    int TripleKills,
    int Overkills,
    int Killtaculars,
    int Killtrocities,
    int Killimanjaros,
    int Killtastrophes,
    int Killpocalypses,
    int Killionaires,
    double OverlayLeftRatio,
    double OverlayTopRatio,
    double OverlayWidthRatio,
    double OverlayHeightRatio,
    IReadOnlyDictionary<string, ObsOverlayPlacement> OverlayPlacements,
    double? MatchmakingSearchRank = null,
    bool ShowLobbyScout = false,
    IReadOnlyList<ObsLobbyPlayer>? LobbyPlayers = null,
    bool LobbyGameConnected = false,
    int LobbySearchId = 0)
{
    public static ObsOverlaySnapshot Empty { get; } = new(
        ShowSessionStats: true,
        ShowNetworkStats: true,
        NetworkModern: false,
        SessionModern: false,
        ShowCombinedOverlay: false,
        ShowMatchmakingWait: false,
        MatchmakingWaitSeconds: null,
        MatchmakingWaitModern: false,
        MatchmakingPopulation: null,
        MatchmakingPlaylistName: "",
        MatchmakingSearchScope: "all gametypes",
        MatchmakingStartedAtUtc: null,
        MatchmakingExpiresAtUtc: null,
        ServerLabel: "SERVER: --",
        VpnRegion: "",
        FirewallStatus: "",
        FirewallStatusColor: "",
        RttMs: null,
        JitterMs: null,
        PacketLossPercent: 0,
        RttHistoryMs: Array.Empty<int?>(),
        UploadKilobytesPerSecond: null,
        DownloadKilobytesPerSecond: null,
        UploadPacketsPerSecond: null,
        DownloadPacketsPerSecond: null,
        Wins: 0,
        Losses: 0,
        GamesPlayed: 0,
        Kills: 0,
        Deaths: 0,
        SessionKd: "--",
        PostGameRecap: null,
        BestSpree: 0,
        DoubleKills: 0,
        TripleKills: 0,
        Overkills: 0,
        Killtaculars: 0,
        Killtrocities: 0,
        Killimanjaros: 0,
        Killtastrophes: 0,
        Killpocalypses: 0,
        Killionaires: 0,
        OverlayLeftRatio: 0,
        OverlayTopRatio: 0,
        OverlayWidthRatio: 1280.0 / 1920.0,
        OverlayHeightRatio: 170.0 / 1080.0,
        OverlayPlacements: new Dictionary<string, ObsOverlayPlacement>());
}

internal sealed record ObsLobbyPlayer(
    string Xuid,
    string Gamertag,
    string SquadLabel,
    string BestServer,
    string Kd,
    string SkillPercentile,
    bool IsMe,
    bool IsHomeServer);

internal sealed record ObsOverlayPlacement(
    double LeftRatio,
    double TopRatio,
    double WidthRatio,
    double HeightRatio);

internal sealed record ObsPostGameRecap(
    bool Won,
    long Kills,
    long Deaths,
    string GameKd,
    string PreviousSessionKd,
    string SessionKd,
    int BestSpree,
    bool IsNewBestSpree,
    string FeaturedMedal,
    IReadOnlyList<ObsMedalDelta> MedalDeltas,
    DateTimeOffset CapturedAtUtc,
    DateTimeOffset ExpiresAtUtc);

internal sealed record ObsMedalDelta(
    string Name,
    int PreviousCount,
    int NewCount,
    int EarnedCount);
