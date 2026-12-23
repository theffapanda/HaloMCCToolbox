using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;

namespace HaloToolbox
{
    public partial class MainWindow
    {
        private static readonly string LobbyNamesFile = Path.Combine(App.ToolboxDataRoot, "lobby-names.json");
        private static readonly TimeSpan LobbyIdentityRequestSpacing = TimeSpan.FromSeconds(1.5);
        private static readonly TimeSpan LobbyIdentityDefaultRateLimitWait = TimeSpan.FromSeconds(60);
        private static readonly TimeSpan LobbyIdentityMaxRateLimitWait = TimeSpan.FromMinutes(10);

        private readonly DispatcherTimer _lobbyIdentityTimer = new() { Interval = TimeSpan.FromSeconds(30) };
        private readonly Dictionary<string, DateTime> _lobbyIdentityRetryAt = new();
        private bool _lobbyIdentityRunning;
        private DateTime _lobbyIdentityBlockedUntil = DateTime.MinValue;
        private int _lobbyIdentityRateLimitStreak;

        private async Task StatsResolveLobbyIdentitiesAsync()
        {
            if (_lobbyIdentityRunning || !_rejoinProxy.IsRunning) return;
            // The lookup service rate-limits by caller, so once it says "too many
            // requests" every further call is wasted until the wait is over.
            if (_lobbyIdentityBlockedUntil > DateTime.UtcNow) return;
            _lobbyIdentityRunning = true;
            try
            {
                List<string> xuids;
                lock (_statsLock)
                    xuids = _statsMatchmakingPings.Values
                        .Where(p => p.ObservedAt >= DateTime.UtcNow.AddMinutes(-30) &&
                            (string.IsNullOrWhiteSpace(p.Gamertag) || StatsLooksLikeXuid(p.Gamertag)))
                        .Select(p => StatsNormalizeXuid(p.Xuid))
                        .Where(x => StatsLooksLikeXuid(x) && !_statsGamertagsByXuid.ContainsKey(x))
                        .Distinct().ToList();

                bool sentRequest = false;
                foreach (string xuid in xuids)
                {
                    if (!_rejoinProxy.IsRunning) break;
                    if (_lobbyIdentityRetryAt.TryGetValue(xuid, out var retryAt) && retryAt > DateTime.UtcNow)
                        continue;
                    // Space requests out: a full lobby sent back to back is a burst
                    // that trips the service's rate limit.
                    if (sentRequest)
                        await Task.Delay(LobbyIdentityRequestSpacing);
                    sentRequest = true;
                    // Back off failures; unchanged lobby traffic does not emit another
                    // observation event to trigger a retry.
                    _lobbyIdentityRetryAt[xuid] = DateTime.UtcNow.AddMinutes(2);
                    try
                    {
                        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                        using var request = new HttpRequestMessage(HttpMethod.Get,
                            $"https://playerdb.co/api/player/xbox/{Uri.EscapeDataString(xuid)}");
                        request.Headers.TryAddWithoutValidation("User-Agent", "HaloMCCToolbox/1.0");
                        using var response = await StatsHttp.SendAsync(request, timeout.Token);
                        if (response.StatusCode == HttpStatusCode.TooManyRequests)
                        {
                            TimeSpan wait = LobbyIdentityRateLimitWait(response);
                            _lobbyIdentityBlockedUntil = DateTime.UtcNow + wait;
                            // Not this player's fault: retry it as soon as the wait ends.
                            _lobbyIdentityRetryAt.Remove(xuid);
                            RejoinFixDiagnostics.Warn("stats",
                                $"Lobby name lookups rate-limited; pausing {wait.TotalSeconds:0} s ({xuids.Count} names pending).");
                            break;
                        }
                        response.EnsureSuccessStatusCode();
                        _lobbyIdentityRateLimitStreak = 0;
                        using var json = JsonDocument.Parse(await response.Content.ReadAsStringAsync(timeout.Token));
                        var player = json.RootElement.GetProperty("data").GetProperty("player");
                        string id = player.GetProperty("id").ToString();
                        string name = player.GetProperty("username").GetString() ?? "";
                        if (StatsNormalizeXuid(id) == xuid && !string.IsNullOrWhiteSpace(name) && !StatsLooksLikeXuid(name))
                        {
                            StatsRememberGamertagForXuid(xuid, name);
                            _lobbyIdentityRetryAt.Remove(xuid);
                            StatsSaveLobbyNames();
                            StatsRebuildCurrentLobbyRows();
                        }
                    }
                    catch (Exception ex)
                    {
                        RejoinFixDiagnostics.Warn("stats", $"Lobby name lookup failed for {StatsShortXuid(xuid)}: {ex.Message}");
                    }
                }
            }
            finally
            {
                _lobbyIdentityRunning = false;
                StatsRebuildCurrentLobbyRows();
                if (_rejoinProxy.IsRunning) _ = StatsFetchCurrentLobbyStats();
            }
        }

        // Use the wait the service asks for; without one, start at a minute and
        // double on each consecutive rate-limit response.
        private TimeSpan LobbyIdentityRateLimitWait(HttpResponseMessage response)
        {
            _lobbyIdentityRateLimitStreak++;
            var retryAfter = response.Headers.RetryAfter;
            TimeSpan? asked = retryAfter?.Delta ??
                (retryAfter?.Date is DateTimeOffset date ? date - DateTimeOffset.UtcNow : null);
            TimeSpan wait = asked is TimeSpan value && value > TimeSpan.Zero
                ? value + TimeSpan.FromSeconds(1)
                : TimeSpan.FromTicks(LobbyIdentityDefaultRateLimitWait.Ticks *
                    (1L << Math.Min(_lobbyIdentityRateLimitStreak - 1, 4)));
            return wait > LobbyIdentityMaxRateLimitWait ? LobbyIdentityMaxRateLimitWait : wait;
        }

        // Names found by lookup are kept across restarts so a player met before
        // costs no request. A name the game itself reports always wins over these.
        private void StatsLoadLobbyNames()
        {
            try
            {
                if (!File.Exists(LobbyNamesFile)) return;
                var loaded = JsonSerializer.Deserialize<Dictionary<string, string>>(File.ReadAllText(LobbyNamesFile));
                if (loaded == null) return;
                foreach (var (xuid, name) in loaded)
                    StatsRememberGamertagForXuid(xuid, name);
            }
            catch { }
        }

        private void StatsSaveLobbyNames()
        {
            try
            {
                Dictionary<string, string> snapshot;
                lock (_statsLock)
                    snapshot = new Dictionary<string, string>(_statsGamertagsByXuid, StringComparer.OrdinalIgnoreCase);
                Directory.CreateDirectory(App.ToolboxDataRoot);
                File.WriteAllText(LobbyNamesFile, JsonSerializer.Serialize(snapshot));
            }
            catch { }
        }
    }
}
