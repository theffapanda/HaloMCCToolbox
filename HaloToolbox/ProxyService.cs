using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32;
using Titanium.Web.Proxy;
using Titanium.Web.Proxy.EventArguments;
using Titanium.Web.Proxy.Models;

namespace HaloToolbox;

public class ProxyService : IDisposable
{
    private const string BanProcessorHost = "banprocessor.svc.halowaypoint.com";
    private const string BanSummaryPath = "/hmcc/bansummary";
    // ── Configuration ─────────────────────────────────────────────────────────
    public const int DefaultPort = 8888;
    public const string DefaultProxyAddress = "127.0.0.1:8888";
    public int Port { get; set; } = DefaultPort;
    private const int CertificateSetupTimeoutMs = 30000;
    private static readonly SemaphoreSlim CertificateSetupLock = new(1, 1);

    // ── State ─────────────────────────────────────────────────────────────────
    public bool IsRunning { get; private set; }

    // Raised on the thread-pool; callers must marshal to the UI thread
    public event EventHandler<ProxyCaptureEntry>? OnRequestCaptured;

    // Raised when the WinHTTP elevation (UAC) is declined — provides the manual command
    public event EventHandler<string>? WinHttpManualSetRequired;

    // Raised when a CascadeMatchmaking session is persisted to disk
    public event EventHandler? OnMatchSessionSaved;

    // Raised when the proxy learns or changes the current player identity.
    public event EventHandler? OnPlayerIdentityChanged;

    // Raised when observed squad context changes between solo / party / unknown.
    public event EventHandler? OnRejoinContextChanged;

    // Raised when crash-restore mode arms or clears so UI-owned helpers can stand down.
    public event EventHandler<bool>? OnCrashRestorePendingChanged;

    // Raised when the proxy learns the active PlayFab dedicated server.
    public event EventHandler<GameServerInfo?>? OnGameServerChanged;

    // Raised when MCC publishes its regional network tab measurements.
    public event EventHandler<NetworkRegionLatency?>? OnNetworkRegionLatencyChanged;

    // Raised when MPSD exposes per-member matchmaking region measurements.
    public event EventHandler<IReadOnlyList<MatchmakingPlayerPing>>? OnMatchmakingPlayerPingsObserved;

    public event EventHandler<SmartMatchWaitEstimate>? OnSmartMatchWaitEstimateChanged;
    public event EventHandler? OnSmartMatchWaitCancelled;
    public event EventHandler? BanSpartanTokenChanged;

    private readonly object _banSpartanTokenLock = new();
    private readonly object _smartMatchAuthLock = new();
    internal DualQueue DualQueue { get; }
    private Dictionary<string, string> _smartMatchRequestHeaders = new(StringComparer.OrdinalIgnoreCase);
    private string _smartMatchServiceConfigId = "";
    private DateTimeOffset _smartMatchAuthCapturedAtUtc;
    private string _smartMatchAuthSourceHost = "";
    private DateTimeOffset? _smartMatchNotAfterUtc;
    private readonly Dictionary<string, DateTimeOffset> _xstsNotAfterByTokenFingerprint = new(StringComparer.Ordinal);
    private string _latestBanSpartanToken = "";
    private DateTimeOffset _latestBanSpartanTokenCapturedAtUtc;
    private string _latestBanSpartanTokenSourceHost = "";


    // In-memory copy of the saved matchmaking session — used for session discovery injection
    private SavedHandleInfo? _lastMatchSession;
    private readonly object _matchActivationLock = new();
    private readonly ConditionalWeakTable<ProxyCaptureEntry, PendingMatchActivation> _pendingMatchActivations = new();
    private long _matchActivationGeneration;
    private long _matchActivationRequestSequence;
    private long _lastConfirmedMatchActivationSequence;
    private sealed record MatchActivationRequestStamp(long Generation, long Sequence);
    private sealed record PendingMatchActivation(
        MatchActivationRequestStamp Stamp,
        string Url,
        Dictionary<string, string> RequestHeaders,
        string RequestBody,
        SavedHandleInfo RequestContext);
    private readonly ConditionalWeakTable<ProxyCaptureEntry, MatchRosterReadStamp> _matchRosterReads = new();
    private sealed record MatchRosterReadStamp(long Generation, string PlayerXuid);
    private sealed record MatchActivationRoster(
        long Generation, string PlayerXuid, string Scid, string TemplateName, string SessionName,
        string Body, string ETag, DateTime ObservedAt);
    private sealed record ProtectedMatchReservation(
        PendingMatchActivation Activation, MatchActivationRoster Roster, DateTime ExpiresAt);
    private MatchActivationRoster? _latestActivationRoster;
    private ProtectedMatchReservation? _protectedMatchReservation;

    // Last observed squad session state — drives solo vs party handling and UI labeling.
    private RejoinSquadState? _lastSquadState;
    private SavedHandleInfo? _lastSquadHandle;

    // Set true when MCC exits and we have a saved match session.  Tells the proxy to
    // (a) do a JIT PUT+handle on the first sessiondirectory request, and
    // (b) force-replace session discovery results (even non-empty).
    // Cleared by ClearSavedMatchSession() or after timeout (5 minutes).
    private bool _pendingCrashRestore;
    private DateTime _pendingCrashRestoreStartedAt = DateTime.MinValue;
    // Separate causal boundary from the timeout clock: a queued exit may be
    // processed well after its physical time, including after a second exit.
    private DateTime _pendingCrashRestoreBoundaryAt = DateTime.MinValue;
    private bool _jitHandleDone;    // prevents repeating activity handle POST
    private bool _jitPutDone;       // prevents repeating PUT /members/me
    private const int CRASH_RESTORE_TIMEOUT_MINUTES = 5;

    // Player's XUID — captured from session discovery URL or handles response
    private string _playerXuid = "";

    // Player's gamertag — captured from X-Xbl-Debug response headers
    private string _playerGamertag = "";

    public string CurrentPlayerGamertag => _playerGamertag;
    public string CurrentPlayerXuid => _playerXuid;

    // Golden-rule guard: the client receives the real MPSD roster whenever it
    // contains the player.  Recovery is a last-resort path only for a live
    // match document from which MPSD has actually removed this player.
    // The service-authoritative path is always preferred.  Recovery is only
    // reachable when the live MPSD match document is present but no longer
    // contains this player (the documented removal/fallback case).
    private const bool EnableSyntheticMatchRecovery = true;
    private string? _cachedInjectedMatchBody;
    private string _cachedInjectedMatchEtag = "";

    // Cached session body from INJECT[Member] — used to fake PUT responses

    // When true, PUT {"members":{"me":null}} to CascadeMatchmaking is blocked
    // so the player stays in the session on MPSD. MCC's rejoin prompt checks
    // session membership when the user queues for matchmaking, so protection
    // remains active for the entire restore window.
    private bool _blockMatchLeave;

    // Ghost session mode: when enabled, fake MPSD responses so MCC thinks it's in
    // the session, while we simultaneously sync with real MPSD in the background.
    // Allows rejoin prompt to appear and function even if MCC temporarily lost session
    // membership. It remains enabled for the restore window even when the
    // independent background MPSD sync succeeds or fails.
    private bool _ghostSessionMode = false;
    private SavedHandleInfo? _ghostSession = null;
    private readonly object _ghostSessionSyncLock = new();
    private Task? _ghostSessionSyncTask;
    private CancellationTokenSource? _ghostSessionSyncCancellation;
    private string _ghostSessionSyncIdentityKey = "";
    private TaskCompletionSource<SynchronizedMatchSnapshot?>? _ghostSessionSynchronizedBodyReady;
    private bool _ghostSessionSyncSuccess = false;
    private string _ghostSessionOriginalConnectionGuid = "";
    private string _ghostSessionOriginalSubscriptionId = "";
    private bool _ghostSessionGuidUpgraded = false;
    private bool _restoreIdentityLatched;
    private string _restoreIdentitySquadSessionName = "";
    private string _restoreConnectionGuid = "";
    private string _restoreSubscriptionId = "";
    private List<string> _restoreChangeTypes = new();
    private int _restoreObservedSquadMemberCount;
    private Dictionary<string, string> _restoreMpsdRequestHeaders = new(StringComparer.OrdinalIgnoreCase);
    private long _localRestoreIdentityGeneration;
    private TaskCompletionSource<LocalRestoreIdentity?>? _localRestoreIdentityReady;
    private readonly ConditionalWeakTable<ProxyCaptureEntry, LocalRestoreRequestStamp> _localRestoreRequests = new();
    private sealed record LocalRestoreRequestStamp(long Generation);
    private BlockedLeaveMatchSnapshot? _blockedLeaveMatchSnapshot;
    private sealed record BlockedLeaveMatchSnapshot(
        long Generation, string Url, string PlayerXuid, string Body, string ETag);
    // A match leave answered locally is still owed to MPSD: MCC believes it
    // left and will not send it again while it keeps running. The debt is paid
    // only after MCC confirms activation of a different match.
    private OwedMatchLeave? _owedMatchLeave;
    private sealed record OwedMatchLeave(
        string Url, string Scid, string TemplateName, string SessionName, string PlayerXuid);
    private sealed record LocalRestoreIdentity(
        long Generation, string Scid, string TemplateName, string SessionName,
        string PlayerXuid, string ConnectionGuid, string SubscriptionId,
        string[] ChangeTypes, int MemberCount, string Gamertag, DateTime SavedAt);

    private sealed record SynchronizedMatchSnapshot(string Body, string ETag);

    private const string PlaceholderConnectionGuid = "12345678-1234-1234-1234-123456789abc";

    // Game server redirection: cache the original game server info from RequestParty,
    // and redirect subsequent requests to use the same server (prevents PlayFab from
    // assigning a different server after restart, which breaks rejoin).
    private GameServerInfo? _cachedGameServerInfo = null;
    private GameServerInfo? _currentObservedGameServerInfo = null;
    private NetworkRegionLatency? _bestNetworkRegionLatency = null;
    private readonly Dictionary<string, MatchmakingPlayerPing> _matchmakingPlayerPings =
        new(StringComparer.OrdinalIgnoreCase);
    private bool _gameServerRedirectionActive = false;


    public bool IsGameServerRedirectionActive => _gameServerRedirectionActive;
    public string CurrentGameServerIp => _currentObservedGameServerInfo?.IPv4Address ?? "";
    public GameServerInfo? CurrentGameServerInfo => _currentObservedGameServerInfo;
    public NetworkRegionLatency? BestNetworkRegionLatency => _bestNetworkRegionLatency;
    public RejoinSessionMode CurrentRejoinMode => _lastSquadState?.Mode ?? RejoinSessionMode.Unknown;
    public string CurrentRejoinModeLabel => CurrentRejoinMode.ToDisplayLabel();
    public int CurrentSquadMemberCount => _lastSquadState?.MemberCount ?? 0;
    public ProxyService()
    {
        _cachedGameServerInfo = LoadPersistedGameServer();
        _lastSquadState = LoadPersistedSquadState();
        _lastSquadHandle = LoadPersistedHandle();
        LoadPersistedBanSpartanToken();
        if (!LoadPersistedSmartMatchAuthorization())
            TryMigratePersistedSmartMatchAuthorization();

        RejoinFixPaths.EnsureRootDirectory();
        DualQueue = new DualQueue(
            SendDualQueueRequestAsync,
            message => RejoinFixDiagnostics.Info("dual-queue", message),
            RejoinFixPaths.DualQueueLearnedFile);
        var menu = new MccMenu(message => RejoinFixDiagnostics.Info("dual-queue", message), RejoinFixPaths.MenuSwitchPicturesDirectory);
        DualQueue.PressMenus = menu.SwitchAsync;
        DualQueue.LookAtMenu = menu.LookAsync;
        DualQueue.GameReport = MccMenu.LastGameReport;
        var schedule = new PlaylistScheduleFeed(RejoinFixPaths.PlaylistScheduleFile, RejoinFixPaths.PlaylistDatabaseFile,
            message => RejoinFixDiagnostics.Info("dual-queue", message));
        DualQueue.OfferedNow = schedule.OfferedNow;
        schedule.Start();
    }

    // Goes straight to Xbox, so the proxy never mistakes these for MCC's own requests.
    private async Task<(int Code, string Body)> SendDualQueueRequestAsync(
        HttpMethod method, string url, string contract, string? body, bool ifMatch, CancellationToken token)
    {
        using var request = CreateSmartMatchRequest(method, new Uri(url), body);
        request.Headers.Remove("X-Xbl-Contract-Version");
        request.Headers.TryAddWithoutValidation("X-Xbl-Contract-Version", contract);
        if (ifMatch)
            request.Headers.TryAddWithoutValidation("If-Match", "*");
        using var response = await _refreshClient.SendAsync(request, token);
        return ((int)response.StatusCode, await response.Content.ReadAsStringAsync(token));
    }

    // A failure here must never break the request MCC is waiting on.
    private static void RunDualQueueHook(Action hook)
    {
        try { hook(); }
        catch (Exception ex) { RejoinFixDiagnostics.Warn("dual-queue", $"Hook failed: {ex.Message}"); }
    }

    private void CaptureSmartMatchAuthorization(
        IReadOnlyDictionary<string, string> headers,
        string serviceConfigId,
        string sourceHost,
        DateTimeOffset capturedAtUtc)
    {
        if (!headers.TryGetValue("Authorization", out string? authorization) ||
            string.IsNullOrWhiteSpace(authorization) ||
            !authorization.StartsWith("XBL3.0 ", StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        Dictionary<string, string> reusableHeaders = new(StringComparer.OrdinalIgnoreCase)
        {
            ["Authorization"] = authorization,
        };
        if (headers.TryGetValue("Accept-Language", out string? acceptLanguage) &&
            !string.IsNullOrWhiteSpace(acceptLanguage))
        {
            reusableHeaders["Accept-Language"] = acceptLanguage;
        }
        if (headers.TryGetValue("User-Agent", out string? userAgent) &&
            !string.IsNullOrWhiteSpace(userAgent))
        {
            reusableHeaders["User-Agent"] = userAgent;
        }

        bool changed;
        string scid;
        DateTimeOffset? notAfterUtc;
        lock (_smartMatchAuthLock)
        {
            // MCC may retry with the rejected token before it obtains a replacement.
            if (string.Equals(authorization, _rejectedPopulationAuthorization, StringComparison.Ordinal))
                return;
            scid = string.IsNullOrWhiteSpace(serviceConfigId)
                ? _smartMatchServiceConfigId
                : serviceConfigId;
            _smartMatchRequestHeaders.TryGetValue("Authorization", out string? existingAuthorization);
            bool authorizationChanged = !string.Equals(existingAuthorization, authorization, StringComparison.Ordinal);
            notAfterUtc = _smartMatchNotAfterUtc;
            if (TryGetXstsTokenFingerprint(authorization, out string tokenFingerprint) &&
                _xstsNotAfterByTokenFingerprint.TryGetValue(tokenFingerprint, out DateTimeOffset matchedNotAfter))
            {
                notAfterUtc = matchedNotAfter;
            }
            else if (authorizationChanged)
            {
                notAfterUtc = null;
            }
            changed = !string.Equals(existingAuthorization, authorization, StringComparison.Ordinal) ||
                      !string.Equals(_smartMatchServiceConfigId, scid, StringComparison.OrdinalIgnoreCase) ||
                      _smartMatchNotAfterUtc != notAfterUtc;

            _smartMatchRequestHeaders = reusableHeaders;
            _smartMatchServiceConfigId = scid;
            _smartMatchAuthCapturedAtUtc = capturedAtUtc;
            _smartMatchAuthSourceHost = sourceHost;
            _smartMatchNotAfterUtc = notAfterUtc;
            if (changed && !string.IsNullOrWhiteSpace(scid))
                PersistSmartMatchAuthorization(authorization, reusableHeaders, scid, capturedAtUtc, sourceHost, notAfterUtc);
        }

        if (changed && !string.IsNullOrWhiteSpace(scid) && notAfterUtc is not null)
            RejoinFixDiagnostics.Info("xsts-probe", "Matched XSTS NotAfter to the newly captured population authorization.");
    }

    private void PersistSmartMatchAuthorization(
        string authorization,
        IReadOnlyDictionary<string, string> headers,
        string serviceConfigId,
        DateTimeOffset capturedAtUtc,
        string sourceHost,
        DateTimeOffset? notAfterUtc)
    {
        try
        {
            RejoinFixPaths.EnsureRootDirectory();
            var payload = new PersistedSmartMatchAuthorization
            {
                ProtectedAuthorization = Convert.ToBase64String(ProtectedData.Protect(
                    Encoding.UTF8.GetBytes(authorization),
                    optionalEntropy: null,
                    DataProtectionScope.CurrentUser)),
                ServiceConfigId = serviceConfigId,
                CapturedAtUtc = capturedAtUtc,
                NotAfterUtc = notAfterUtc,
                SourceHost = sourceHost,
                AcceptLanguage = headers.TryGetValue("Accept-Language", out string? acceptLanguage)
                    ? acceptLanguage
                    : "",
                UserAgent = headers.TryGetValue("User-Agent", out string? userAgent)
                    ? userAgent
                    : "",
            };
            File.WriteAllText(
                RejoinFixPaths.SmartMatchAuthFile,
                JsonSerializer.Serialize(payload));
            RejoinFixDiagnostics.Info("smartmatch", $"Saved encrypted population authorization from {sourceHost}.");
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("smartmatch", $"Failed to persist encrypted population authorization: {ex.Message}");
        }
    }

    private bool LoadPersistedSmartMatchAuthorization()
    {
        try
        {
            if (!File.Exists(RejoinFixPaths.SmartMatchAuthFile))
                return false;

            var payload = JsonSerializer.Deserialize<PersistedSmartMatchAuthorization>(
                File.ReadAllText(RejoinFixPaths.SmartMatchAuthFile));
            if (payload is null ||
                string.IsNullOrWhiteSpace(payload.ProtectedAuthorization) ||
                string.IsNullOrWhiteSpace(payload.ServiceConfigId))
            {
                return false;
            }

            string authorization = Encoding.UTF8.GetString(ProtectedData.Unprotect(
                Convert.FromBase64String(payload.ProtectedAuthorization),
                optionalEntropy: null,
                DataProtectionScope.CurrentUser));
            if (string.IsNullOrWhiteSpace(authorization) ||
                !authorization.StartsWith("XBL3.0 ", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            var headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                ["Authorization"] = authorization,
            };
            if (!string.IsNullOrWhiteSpace(payload.AcceptLanguage))
                headers["Accept-Language"] = payload.AcceptLanguage;
            if (!string.IsNullOrWhiteSpace(payload.UserAgent))
                headers["User-Agent"] = payload.UserAgent;

            lock (_smartMatchAuthLock)
            {
                _smartMatchRequestHeaders = headers;
                _smartMatchServiceConfigId = payload.ServiceConfigId;
                _smartMatchAuthCapturedAtUtc = payload.CapturedAtUtc;
                _smartMatchAuthSourceHost = payload.SourceHost;
                _smartMatchNotAfterUtc = payload.NotAfterUtc;
            }

            RejoinFixDiagnostics.Info("smartmatch", "Loaded encrypted population authorization from disk.");
            return true;
        }
        catch (Exception ex)
        {
            try { File.Delete(RejoinFixPaths.SmartMatchAuthFile); } catch { }
            RejoinFixDiagnostics.Warn("smartmatch", $"Discarded unreadable population authorization: {ex.Message}");
            return false;
        }
    }

    private void TryMigratePersistedSmartMatchAuthorization()
    {
        var candidates = new List<SavedHandleInfo>();
        if (_lastSquadHandle is not null)
            candidates.Add(_lastSquadHandle);

        try
        {
            if (File.Exists(RejoinFixPaths.LastMatchSessionFile))
            {
                var match = JsonSerializer.Deserialize<SavedHandleInfo>(
                    File.ReadAllText(RejoinFixPaths.LastMatchSessionFile));
                if (match is not null)
                    candidates.Add(match);
            }
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("smartmatch", $"Could not inspect saved match authorization: {ex.Message}");
        }

        SavedHandleInfo? candidate = candidates
            .Where(x => !string.IsNullOrWhiteSpace(x.Scid) && x.RequestHeaders.ContainsKey("Authorization"))
            .OrderByDescending(x => x.SavedAt)
            .FirstOrDefault();
        if (candidate is null)
            return;

        CaptureSmartMatchAuthorization(
            candidate.RequestHeaders,
            candidate.Scid,
            "saved Xbox session",
            new DateTimeOffset(DateTime.SpecifyKind(candidate.SavedAt, DateTimeKind.Utc)));
        RejoinFixDiagnostics.Info("smartmatch", "Migrated saved Xbox session authorization into the encrypted population cache.");
    }

    private void ClearPersistedSmartMatchAuthorization(string? expectedAuthorization = null)
    {
        lock (_smartMatchAuthLock)
        {
            _smartMatchRequestHeaders.TryGetValue("Authorization", out string? currentAuthorization);
            if (!string.IsNullOrWhiteSpace(expectedAuthorization) &&
                !string.Equals(expectedAuthorization, currentAuthorization, StringComparison.Ordinal))
            {
                return;
            }

            _smartMatchRequestHeaders = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            // Retain the non-secret title ID so newly observed authorization can
            // resume population polling without waiting for another /serviceconfigs request.
            _smartMatchAuthCapturedAtUtc = default;
            _smartMatchAuthSourceHost = "";
            _smartMatchNotAfterUtc = null;
            _rejectedPopulationAuthorization = currentAuthorization;
            // Keep deletion under the capture lock so it cannot delete a newer token's cache.
            try { File.Delete(RejoinFixPaths.SmartMatchAuthFile); } catch { }
        }

        RejoinFixDiagnostics.Warn("smartmatch", "Discarded expired population authorization after HTTP 401.");
    }

    private sealed class PersistedSmartMatchAuthorization
    {
        public string ProtectedAuthorization { get; set; } = "";
        public string ServiceConfigId { get; set; } = "";
        public DateTimeOffset CapturedAtUtc { get; set; }
        public DateTimeOffset? NotAfterUtc { get; set; }
        public string SourceHost { get; set; } = "";
        public string AcceptLanguage { get; set; } = "";
        public string UserAgent { get; set; } = "";
    }

    public void CaptureBanSpartanToken(string token, DateTimeOffset capturedAtUtc, string sourceHost)
    {
        if (string.IsNullOrWhiteSpace(token))
            return;

        lock (_banSpartanTokenLock)
        {
            _latestBanSpartanToken = token;
            _latestBanSpartanTokenCapturedAtUtc = capturedAtUtc;
            _latestBanSpartanTokenSourceHost = sourceHost;
        }

        PersistBanSpartanToken(token, capturedAtUtc, sourceHost);
        BanSpartanTokenChanged?.Invoke(this, EventArgs.Empty);
    }

    public bool TryGetLatestBanSpartanToken(
        out string token,
        out DateTimeOffset capturedAtUtc,
        out string sourceHost)
    {
        lock (_banSpartanTokenLock)
        {
            token = _latestBanSpartanToken;
            capturedAtUtc = _latestBanSpartanTokenCapturedAtUtc;
            sourceHost = _latestBanSpartanTokenSourceHost;

            if (string.IsNullOrWhiteSpace(token))
                return false;

            return true;
        }
    }

    public void ClearBanSpartanToken(string token)
    {
        lock (_banSpartanTokenLock)
        {
            if (!string.Equals(_latestBanSpartanToken, token, StringComparison.Ordinal))
                return;

            _latestBanSpartanToken = "";
            _latestBanSpartanTokenCapturedAtUtc = default;
            _latestBanSpartanTokenSourceHost = "";
        }

        try { File.Delete(RejoinFixPaths.BanSpartanTokenFile); } catch { }
        BanSpartanTokenChanged?.Invoke(this, EventArgs.Empty);
    }

    private void PersistBanSpartanToken(string token, DateTimeOffset capturedAtUtc, string sourceHost)
    {
        try
        {
            RejoinFixPaths.EnsureRootDirectory();
            var payload = new PersistedBanSpartanToken
            {
                ProtectedToken = Convert.ToBase64String(ProtectedData.Protect(
                    Encoding.UTF8.GetBytes(token),
                    optionalEntropy: null,
                    DataProtectionScope.CurrentUser)),
                CapturedAtUtc = capturedAtUtc,
                SourceHost = sourceHost,
            };

            File.WriteAllText(RejoinFixPaths.BanSpartanTokenFile, JsonSerializer.Serialize(payload));
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("ban-checker", $"Failed to persist encrypted banprocessor token: {ex.Message}");
        }
    }

    private void LoadPersistedBanSpartanToken()
    {
        try
        {
            string path = RejoinFixPaths.BanSpartanTokenFile;
            if (!File.Exists(path))
                return;

            var payload = JsonSerializer.Deserialize<PersistedBanSpartanToken>(File.ReadAllText(path));
            if (payload is null || string.IsNullOrWhiteSpace(payload.ProtectedToken))
                return;

            byte[] encrypted = Convert.FromBase64String(payload.ProtectedToken);
            string token = Encoding.UTF8.GetString(ProtectedData.Unprotect(
                encrypted,
                optionalEntropy: null,
                DataProtectionScope.CurrentUser));

            if (string.IsNullOrWhiteSpace(token))
                return;

            lock (_banSpartanTokenLock)
            {
                _latestBanSpartanToken = token;
                _latestBanSpartanTokenCapturedAtUtc = payload.CapturedAtUtc;
                _latestBanSpartanTokenSourceHost = payload.SourceHost;
            }
        }
        catch (Exception ex)
        {
            try { File.Delete(RejoinFixPaths.BanSpartanTokenFile); } catch { }
            RejoinFixDiagnostics.Warn("ban-checker", $"Failed to load encrypted banprocessor token: {ex.Message}");
        }
    }

    private sealed class PersistedBanSpartanToken
    {
        public string ProtectedToken { get; set; } = "";
        public DateTimeOffset CapturedAtUtc { get; set; }
        public string SourceHost { get; set; } = "";
    }

    /// <summary>Clears cached game server info and disables redirection.</summary>
    public void ClearGameServerRedirection()
    {
        _cachedGameServerInfo = null;
        _currentObservedGameServerInfo = null;
        _gameServerRedirectionActive = false;
        // Also clear the persisted file
        try { File.Delete(GetGameServerCacheFile()); } catch { /* ignore */ }
        OnGameServerChanged?.Invoke(this, null);
    }

    private void SetCurrentGameServer(GameServerInfo serverInfo)
    {
        if (string.IsNullOrWhiteSpace(serverInfo.IPv4Address))
            return;

        _cachedGameServerInfo = serverInfo;
        _currentObservedGameServerInfo = serverInfo;
        PersistGameServerToDisk(serverInfo);
        string region = GameServerRegionResolver.GetRegionLabel(serverInfo);
        RunDualQueueHook(() => DualQueue.ObserveServer(string.IsNullOrWhiteSpace(region) ? serverInfo.Region : region));
        OnGameServerChanged?.Invoke(this, serverInfo);
    }

    /// <summary>Get the path to the cached game server file.</summary>
    private static string GetGameServerCacheFile() =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                     "HaloMCCToolbox", "RejoinFix", "last-game-server.json");

    /// <summary>Save the game server info to disk so it survives proxy restart.</summary>
    public void PersistGameServerToDisk(GameServerInfo serverInfo)
    {
        try
        {
            var dir = Path.GetDirectoryName(GetGameServerCacheFile());
            if (!Directory.Exists(dir))
                Directory.CreateDirectory(dir!);

            var json = JsonSerializer.Serialize(serverInfo, new JsonSerializerOptions { WriteIndented = true });
            File.WriteAllText(GetGameServerCacheFile(), json);
        }
        catch (Exception ex)
        {
            // Best-effort; don't break proxy if file write fails
            RejoinFixDiagnostics.Warn("game-server", $"Failed to persist cached game server: {ex.Message}");
            Debug.WriteLine($"Failed to persist game server: {ex.Message}");
        }
    }

    /// <summary>Load the persisted game server info from disk.</summary>
    private GameServerInfo? LoadPersistedGameServer()
    {
        try
        {
            var filePath = GetGameServerCacheFile();
            if (!File.Exists(filePath))
                return null;

            var json = File.ReadAllText(filePath);
            return JsonSerializer.Deserialize<GameServerInfo>(json);
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("game-server", $"Failed to load cached game server: {ex.Message}");
            Debug.WriteLine($"Failed to load persisted game server: {ex.Message}");
            return null;
        }
    }

    private RejoinSquadState? LoadPersistedSquadState()
    {
        try
        {
            if (!File.Exists(RejoinFixPaths.LastSquadStateFile))
                return null;

            var json = File.ReadAllText(RejoinFixPaths.LastSquadStateFile);
            return JsonSerializer.Deserialize<RejoinSquadState>(json);
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("squad", $"Failed to load cached squad state: {ex.Message}");
            return null;
        }
    }

    private SavedHandleInfo? LoadPersistedHandle()
    {
        try
        {
            if (!File.Exists(RejoinFixPaths.LastHandleFile))
                return null;

            var json = File.ReadAllText(RejoinFixPaths.LastHandleFile);
            return JsonSerializer.Deserialize<SavedHandleInfo>(json);
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("capture", $"Failed to load cached activity handle: {ex.Message}");
            return null;
        }
    }

    /// <summary>Signals that MCC just crashed and we should force-inject on next discovery.</summary>
    public void SetPendingCrashRestore(SavedHandleInfo? matchSession = null)
    {
        lock (_matchActivationLock)
        {
            // Two request callbacks can infer the same restart concurrently.
            // Ensure must preserve the first replacement identity and generation.
            if (_pendingCrashRestore || _stopRequested)
                return;
            ArmCrashRestoreLocked(matchSession, DateTime.UtcNow);
        }
    }

    internal RejoinExitArmResult ArmCrashRestoreFromProcessExit(
        SavedHandleInfo matchSession, MccExitObservation exit)
    {
        lock (_matchActivationLock)
        {
            if (_stopRequested)
                return RejoinExitArmResult.AlreadyCovered;
            // The UI's disk read can race a newly confirmed activation. The
            // current service-confirmed target wins over that older snapshot.
            var target = _lastMatchSession ?? matchSession;
            var result = RejoinRestoreLifetime.DecideExit(exit, target.SavedAt,
                _pendingCrashRestore, _pendingCrashRestoreBoundaryAt);
            if (result != RejoinExitArmResult.Armed)
                return result;
            ArmCrashRestoreLocked(target, exit.ExitedAtUtc ?? exit.ObservedAtUtc);
            // MPSD drops a member roughly 20 seconds after its connection dies.
            // Hold the seat with a Toolbox-owned connection until MCC is back.
            StartSeatHoldLocked(_ghostSession ?? target);
            return RejoinExitArmResult.Armed;
        }
    }

    // Caller holds _matchActivationLock. Only a new, established process
    // boundary may replace an already pending identity generation.
    private void ArmCrashRestoreLocked(SavedHandleInfo? matchSession, DateTime boundaryAtUtc)
    {
            CancelLocalRestoreIdentityReadiness();
            _protectedMatchReservation = null;
            _latestActivationRoster = null;
            _matchRosterReads.Clear();
            _pendingCrashRestore = true;
            _pendingCrashRestoreStartedAt = DateTime.UtcNow;  // Start timeout clock
            _pendingCrashRestoreBoundaryAt = boundaryAtUtc;
            _jitHandleDone = false;
            _jitPutDone = false;
            _cachedInjectedMatchBody = null;
            _cachedInjectedMatchEtag = "";
            _blockMatchLeave = true;

            // RACE CONDITION FIX: Accept matchSession parameter from caller (MainWindow)
            // to ensure we don't rely on _lastMatchSession timing. Prefer the stronger
            // restore source so a post-crash solo-looking capture cannot replace a
            // pre-crash squad capture.
            if (matchSession is not null &&
                (_lastMatchSession is null || IsBetterRestoreSource(matchSession, _lastMatchSession)))
            {
                _lastMatchSession = matchSession;
                RejoinFixDiagnostics.Info("restore", $"Recovered saved match session from UI state: {matchSession.TemplateName}/{matchSession.SessionShort}");
                Debug.WriteLine($"[RESTORE] Match session restored from parameter: {matchSession.TemplateName}/{matchSession.SessionShort}");
            }

            // Enable aggressive ghost session mode
            if (_lastMatchSession is not null)
            {
                if (string.IsNullOrWhiteSpace(_playerXuid) &&
                    !string.IsNullOrWhiteSpace(_lastMatchSession.PlayerXuid))
                {
                    _playerXuid = _lastMatchSession.PlayerXuid;
                }

                _ghostSessionMode = true;
                _ghostSession = _lastMatchSession;
                _ghostSessionSyncSuccess = false;
                _ghostSessionOriginalConnectionGuid = _ghostSession.ConnectionGuid ?? "";
                _ghostSessionOriginalSubscriptionId = _ghostSession.SubscriptionId ?? "";
                _ghostSessionGuidUpgraded = false;
                ResetRestoreIdentityLatch();

                // The match-session write must use the replacement GUID published by
                // the restarted MCC process. Starting here races MCC startup and can
                // write the stale pre-crash GUID instead.
                ResetGhostSessionSync();
                RejoinFixDiagnostics.Info(
                    "restore",
                    $"Crash restore armed for {_ghostSession.TemplateName}/{_ghostSession.SessionShort}; waiting for replacement connection GUID before MPSD sync.");
            }

            OnCrashRestorePendingChanged?.Invoke(this, true);
    }

    public void ClearGhostSessionMode()
    {
        lock (_matchActivationLock)
        {
            CancelGhostSessionSync();
            ReleaseSeatHoldLocked("restore state was cleared");
            _ghostSessionMode = false;
            _ghostSession = null;
            _ghostSessionSyncSuccess = false;
            _ghostSessionOriginalConnectionGuid = "";
            _ghostSessionOriginalSubscriptionId = "";
            _ghostSessionGuidUpgraded = false;
            ResetRestoreIdentityLatch();
        }
    }

    public bool IsGhostSessionActive() => _ghostSessionMode;

    /// <summary>Check if crash restore timeout has expired and clear if needed.</summary>
    private void CheckAndClearPendingCrashRestoreTimeout()
    {
        if (_pendingCrashRestore && _pendingCrashRestoreStartedAt != DateTime.MinValue)
        {
            if ((DateTime.UtcNow - _pendingCrashRestoreStartedAt).TotalMinutes > CRASH_RESTORE_TIMEOUT_MINUTES)
            {
                RejoinFixDiagnostics.Warn("restore", $"Crash restore timed out after {CRASH_RESTORE_TIMEOUT_MINUTES} minutes; clearing saved session.");
                Debug.WriteLine($"[TIMEOUT] Crash restore exceeded {CRASH_RESTORE_TIMEOUT_MINUTES} minutes - clearing pending state");
                ClearSavedMatchSession();  // This will clear the flag and related state
            }
        }
    }

    // ── Internals ─────────────────────────────────────────────────────────────
    private ProxyServer?           _server;
    private ExplicitProxyEndPoint? _endpoint;
    private volatile bool _stopRequested;
    private long _proxyRunGeneration;

    // ── Domain filter ─────────────────────────────────────────────────────────
    //
    // IMPORTANT: use the most specific suffix possible.
    //
    // BeforeTunnelConnectRequest below sets DecryptSsl=false for any host NOT in this
    // list, so only these hosts are SSL-intercepted.  Everything else
    // (presence-heartbeat, userpresence, auth, …) becomes a plain TCP
    // tunnel with zero TLS overhead and zero interference with Xbox Live session state.
    private static readonly string[] _watchedDomains =
    [
        "halowaypoint.com",              // Halo Waypoint API + Spartan token extraction
        "sessiondirectory.xboxlive.com", // Xbox Live MPSD — session documents with skill data
        "smartmatch.xboxlive.com",       // Xbox Live SmartMatch queue ticket estimates
        "playfabapi.com",                // PlayFab matchmaking / telemetry
        "xsts.auth.xboxlive.com",        // Temporary NotAfter visibility probe
    ];

    private static readonly string[] _xboxShellProcessNames =
    [
        "GameBar",
        "GameBarFTServer",
        "GameBarPresenceWriter",
        "XboxApp",
        "XboxPcApp",
        "XboxPcAppFT",
        "XboxGameBarWidgets",
        "XboxGamingOverlay",
        "GamingServices",
        "GamingServicesNet",
    ];

    private static readonly string[] _systemProxyBypassHosts =
    [
        "localhost",
        "127.0.0.1",
        "<local>",
        "*.auth.xboxlive.com",
        "accounts.xboxlive.com",
        "achievements.xboxlive.com",
        "activityhub.xboxlive.com",
        "avty.xboxlive.com",
        "clubhub.xboxlive.com",
        "conversationhub.xboxlive.com",
        "gameclipsmetadata.xboxlive.com",
        "peoplehub.xboxlive.com",
        "privacy.xboxlive.com",
        "profile.xboxlive.com",
        "reputation.xboxlive.com",
        "social.xboxlive.com",
        "titlehub.xboxlive.com",
        "user.auth.xboxlive.com",
        "userpresence.xboxlive.com",
        "userstats.xboxlive.com",
        "xblmessaging.xboxlive.com",
        "presence-heartbeat.xboxlive.com",
        "xnotify.xboxlive.com",
    ];

    // Bodies to skip even within watched domains.
    // banprocessor.svc.halowaypoint.com → under halowaypoint.com → still watched;
    // skip its body to avoid any stall on the ban-check response.
    private static readonly string[] _bypassHosts =
    [
        "banprocessor",  // MCC ban-check — may use unusual response format; skip body read
    ];

    // HttpClient that bypasses the proxy for our own out-of-band MPSD reads.
    // UseProxy=false prevents our ETag-refresh GETs from being re-intercepted by ourselves.
    // Short timeout: this sits on the hot path of MCC's session PUT; 3 s is generous.
    private static readonly HttpClient _refreshClient = new(
        new HttpClientHandler { UseProxy = false })
    {
        Timeout = TimeSpan.FromSeconds(3),
    };

    // ── Certificate storage ───────────────────────────────────────────────────
    private static string CertStorePath => RejoinFixPaths.ProxyRootCertificateFile;

    // ── Start / Stop ──────────────────────────────────────────────────────────
    private void BeginProxyRun()
    {
        lock (_matchActivationLock)
        {
            _proxyRunGeneration++;
            _stopRequested = false;
            // Proxy OFF/ON is not a new MCC process. Keep its captured tuple,
            // but recreate readiness so missing-member reads can use it again.
            if (_pendingCrashRestore && _ghostSession is not null)
            {
                CancelLocalRestoreIdentityReadiness();
                _localRestoreIdentityReady = new TaskCompletionSource<LocalRestoreIdentity?>(
                    TaskCreationOptions.RunContinuationsAsynchronously);
                PublishLocalRestoreIdentity();
            }
        }
    }

    private void EndProxyRun()
    {
        lock (_matchActivationLock)
        {
            _proxyRunGeneration++;
            _stopRequested = true;
            InvalidatePendingMatchActivations();
            CancelLocalRestoreIdentityReadiness();
            CancelGhostSessionSync();
            ReleaseSeatHoldLocked("proxy stopped");
        }
    }

    private bool IsCurrentProxyRun(long generation)
    {
        lock (_matchActivationLock)
            return !_stopRequested && generation == _proxyRunGeneration;
    }

    public async Task StartAsync()
    {
        if (IsRunning) return;

        // Explicit opt-in for the isolated routing prototype. Never change Windows
        // proxy settings in this mode; the external test router owns admission.
        bool listenerOnlyPrototype = Environment.GetEnvironmentVariable("HALO_SCOPED_PROXY_PROTOTYPE") == "1";
        if (listenerOnlyPrototype) Port = 18888;

        var staleRecovery = ToolboxWinInetProxy.RecoverStaleProxy();
        if (staleRecovery is StaleProxyRecoveryResult.RestoredSavedSettings or StaleProxyRecoveryResult.DisabledLegacyProxy)
            RejoinFixDiagnostics.Warn("proxy", $"Recovered stale Windows proxy settings before startup ({staleRecovery}).");

        BeginProxyRun();
        Directory.CreateDirectory(Path.GetDirectoryName(CertStorePath)!);

        ProxyServer? server = null;
        ExplicitProxyEndPoint? endpoint = null;
        bool winInetProxySet = false;

        try
        {
            server = await CreateProxyServerWithCertificateAsync();
            server.BeforeRequest  += OnBeforeRequestAsync;
            server.BeforeResponse += OnBeforeResponseAsync;

            endpoint = new ExplicitProxyEndPoint(IPAddress.Loopback, Port, decryptSsl: true);
            // BeforeTunnelConnectRequest lives on the endpoint, not the server.
            // It must be registered after the endpoint is created.
            endpoint.BeforeTunnelConnectRequest += OnBeforeTunnelConnectRequest;
            server.AddEndPoint(endpoint);
            await server.StartAsync();

            _server = server;
            _endpoint = endpoint;

            // WinINet proxy (no admin required)
            if (!listenerOnlyPrototype)
            {
                SetWinINetProxy($"127.0.0.1:{Port}");
                winInetProxySet = true;
            }
            IsRunning = true;

            // WinHTTP proxy: Halo MCC uses WinHTTP, not WinINet.
            if (!listenerOnlyPrototype) TrySetWinHttpProxy();

            if (!_stopRequested)
            {
                RejoinFixDiagnostics.Info("proxy", $"Proxy started on 127.0.0.1:{Port}.");
            }
        }
        catch
        {
            CleanupFailedStart(server, endpoint, winInetProxySet);
            throw;
        }
    }

    private static async Task<ProxyServer> CreateProxyServerWithCertificateAsync()
    {
        bool certificateWasMissing = !File.Exists(CertStorePath);
        if (certificateWasMissing)
            RejoinFixDiagnostics.Info("proxy", "Proxy root certificate is missing; creating and trusting a new certificate.");

        if (!await CertificateSetupLock.WaitAsync(TimeSpan.FromSeconds(5)))
            throw new TimeoutException("Titanium proxy certificate setup is already running. Wait a moment, then relaunch Rejoin Fix.");

        bool releaseLockInFinally = true;

        try
        {
            var setupTask = Task.Run(() =>
            {
                var server = new ProxyServer();
                server.CertificateManager.PfxFilePath = CertStorePath;
                server.CertificateManager.PfxPassword = "halointel-proxy";

                // Install CA into CurrentUser\Root; this can show a one-time Windows trust dialog.
                // Keep it off the WPF thread so a first-run certificate prompt cannot freeze Toolbox.
#pragma warning disable CS0618
                server.CertificateManager.EnsureRootCertificate(
                    userTrustRootCertificate:    true,
                    machineTrustRootCertificate: false,
                    trustRootCertificateAsAdmin: false);
#pragma warning restore CS0618

                return server;
            });

            if (await Task.WhenAny(setupTask, Task.Delay(CertificateSetupTimeoutMs)) != setupTask)
            {
                RejoinFixDiagnostics.Error("proxy", "Timed out while creating or trusting the Titanium proxy certificate.");
                releaseLockInFinally = false;
                _ = setupTask.ContinueWith(t =>
                {
                    _ = t.Exception;
                    CertificateSetupLock.Release();
                }, TaskScheduler.Default);
                throw new TimeoutException("Titanium proxy certificate setup timed out. Close any certificate/trust prompts, then relaunch Rejoin Fix.");
            }

            var proxyServer = await setupTask;
            if (certificateWasMissing)
                RejoinFixDiagnostics.Info("proxy", "Proxy root certificate was created and trusted.");

            return proxyServer;
        }
        finally
        {
            if (releaseLockInFinally)
                CertificateSetupLock.Release();
        }
    }

    private void CleanupFailedStart(ProxyServer? server, ExplicitProxyEndPoint? endpoint, bool restoreWinInetProxy)
    {
        EndProxyRun();

        try
        {
            if (restoreWinInetProxy)
                RestoreWinINetProxy();
        }
        catch { }

        ToolboxWinHttpProxy.RestoreForOwner(Environment.ProcessId);

        try
        {
            if (server is not null)
            {
                server.BeforeRequest  -= OnBeforeRequestAsync;
                server.BeforeResponse -= OnBeforeResponseAsync;
            }

            if (endpoint is not null)
                endpoint.BeforeTunnelConnectRequest -= OnBeforeTunnelConnectRequest;

            server?.Stop();
            server?.Dispose();
        }
        catch
        {
            // Startup failed already; cleanup is best effort so the original error stays visible.
        }

        _server = null;
        _endpoint = null;
        IsRunning = false;
    }

    public void Stop()
    {
        EndProxyRun();
        DualQueue.Shutdown(TimeSpan.FromSeconds(3));

        // Always attempt restoration. Startup can be interrupted after Windows
        // was changed but before IsRunning was committed.
        try { RestoreWinINetProxy(); }
        catch { }
        try { ToolboxWinHttpProxy.RestoreForOwner(Environment.ProcessId); }
        catch { }

        if (!IsRunning && _server is null)
            return;

        try
        {
            if (_server is not null)
            {
                _server.BeforeRequest  -= OnBeforeRequestAsync;
                _server.BeforeResponse -= OnBeforeResponseAsync;
                if (_endpoint is not null)
                    _endpoint.BeforeTunnelConnectRequest -= OnBeforeTunnelConnectRequest;
                try { _server.Stop(); }
                catch { }
                try { _server.Dispose(); }
                catch { }
            }
        }
        finally
        {
            _endpoint = null;
            _server = null;
            IsRunning = false;
        }
        RejoinFixDiagnostics.Info("proxy", "Proxy stopped and system proxy settings were restored.");
    }

    // ── Tunnel-connect filter ─────────────────────────────────────────────────
    //
    // With decryptSsl:true on the endpoint, Titanium would MITM every HTTPS
    // connection by default — including presence heartbeats and auth —
    // adding TLS handshake overhead that disrupts Xbox Live session state.
    //
    // Here we opt non-watched domains OUT of SSL decryption: they become plain
    // TCP tunnels (zero overhead).  Known Xbox shell clients also stay tunneled
    // on shared Xbox hosts so Game Bar can coexist with MCC rejoin capture.
    private Task OnBeforeTunnelConnectRequest(object sender, TunnelConnectSessionEventArgs e)
    {
        e.DecryptSsl = ShouldDecryptTunnel(
            e.HttpClient.Request.RequestUri.Host,
            e.HttpClient.ProcessId.Value);
        return Task.CompletedTask;
    }

    // ── Request intercept ─────────────────────────────────────────────────────
    //
    // For most MPSD writes (PUT to /sessions/) we do NOT read the request body:
    // MCC sends gzip-compressed PUT bodies, and if Titanium decompresses via
    // GetRequestBodyAsString() then SetRequestBodyString() re-sends plain text
    // with Content-Encoding: gzip still set — the MPSD server rejects it.
    //
    // For /handles POST/PUT we safely peek at the body using raw bytes:
    //   GetRequestBody()  → raw bytes (no decompression by Titanium)
    //   SetRequestBody()  → restores the exact same bytes unchanged
    //   TryDecompressGzip → decompress locally for display only
    // This gives us visibility into rejoin handle creation without touching the wire.
    private async Task OnBeforeRequestAsync(object sender, SessionEventArgs e)
    {
        var req = e.HttpClient.Request;
        if (!IsDomainWatched(req.RequestUri.Host)) return;
        long proxyRunGeneration;
        lock (_matchActivationLock) proxyRunGeneration = _proxyRunGeneration;
        var localRestoreRequestStamp = CaptureLocalRestoreRequestStamp(req.Method, req.Url);
        var matchActivationStamp = CaptureMatchActivationRequestStamp(req.Method, req.RequestUri);
        var matchRosterReadStamp = CaptureMatchRosterReadStamp(req.Method, req.RequestUri);

        var headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var h in req.Headers)
            headers[h.Name] = h.Value;

        if (req.Method == "PUT" &&
            req.RequestUri.AbsolutePath.Contains("/CascadeSquadSession/sessions/", StringComparison.OrdinalIgnoreCase))
        {
            var rawBytes = await e.GetRequestBody();
            e.SetRequestBody(rawBytes);
            string? contentEncoding = null;
            foreach (var header in req.Headers)
            {
                if (header.Name.Equals("Content-Encoding", StringComparison.OrdinalIgnoreCase))
                {
                    contentEncoding = header.Value;
                    break;
                }
            }
            string body = TryDecompressGzip(rawBytes, contentEncoding);
            lock (_matchActivationLock)
            {
                // A body read can outlive proxy OFF/ON. Ordinary MCC crash
                // arms do not change this run stamp and remain admissible.
                if (!IsCurrentProxyRun(proxyRunGeneration)) return;
                ObserveSquadSessionDocument(req.Url, body, "request-put");
                TryUpgradeGhostSessionConnectionIdentity(req.Url, body, headers);
            }
        }

        var requestUri = req.RequestUri;

        if (string.Equals(req.Method, "GET", StringComparison.OrdinalIgnoreCase) &&
            requestUri is not null &&
            requestUri.Host.Equals(BanProcessorHost, StringComparison.OrdinalIgnoreCase) &&
            requestUri.AbsolutePath.StartsWith(BanSummaryPath, StringComparison.OrdinalIgnoreCase) &&
            headers.TryGetValue("X-343-Authorization-Spartan", out var banToken))
        {
            CaptureBanSpartanToken(banToken, DateTimeOffset.UtcNow, BanProcessorHost);
        }

        // ── Capture auth headers for background polling ────────────────────
        bool isXstsProbe = req.RequestUri.Host.Equals("xsts.auth.xboxlive.com", StringComparison.OrdinalIgnoreCase);
        var entry = new ProxyCaptureEntry
        {
            Method         = req.Method ?? "",
            Url            = req.Url,
            Host           = req.RequestUri.Host,
            Path           = req.RequestUri.PathAndQuery,
            // XSTS requests can carry credentials and token material. Keep them
            // out of the capture list while this temporary response probe is active.
            RequestHeaders = isXstsProbe ? new Dictionary<string, string>() : headers,
            RequestBody    = isXstsProbe ? "[redacted XSTS request]" : "",
        };
        if (localRestoreRequestStamp is not null)
            _localRestoreRequests.Add(entry, localRestoreRequestStamp);
        if (matchRosterReadStamp is not null)
            _matchRosterReads.Add(entry, matchRosterReadStamp);

        if (req.RequestUri.Host.EndsWith("xboxlive.com", StringComparison.OrdinalIgnoreCase))
        {
            var segments = req.RequestUri.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries);
            int serviceConfigsIndex = Array.FindIndex(segments, x => x.Equals("serviceconfigs", StringComparison.OrdinalIgnoreCase));
            string serviceConfigId = serviceConfigsIndex >= 0 && serviceConfigsIndex + 1 < segments.Length
                ? segments[serviceConfigsIndex + 1]
                : "";
            CaptureSmartMatchAuthorization(
                headers,
                serviceConfigId,
                req.RequestUri.Host,
                DateTimeOffset.UtcNow);
        }

        // Safely capture request body for /handles endpoints (rejoin handle observation)
        if (req.HasBody && ShouldCaptureRequestBody(req))
        {
            var rawBytes = await e.GetRequestBody();
            e.SetRequestBody(rawBytes);  // restore exact bytes — no Content-Encoding change
            headers.TryGetValue("content-encoding", out var ce);
            entry.RequestBody = TryDecompressGzip(rawBytes, ce);

            if (req.Method == "PUT")
                RunDualQueueHook(() => DualQueue.ObserveSessionPut(req.RequestUri, entry.RequestBody));

            // Persist to disk IMMEDIATELY — before awaiting the response — so a game
            // crash between the request and response doesn't lose the game session ref.
            if (req.RequestUri.Host.EndsWith("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase) &&
                req.RequestUri.AbsolutePath.Contains("/handles", StringComparison.OrdinalIgnoreCase))
            {
                PersistHandleToDisk(entry.RequestBody, headers);
            }

        }


        if (_pendingCrashRestore &&
            req.Method == "POST" &&
            req.RequestUri.Host.EndsWith("playfabapi.com", StringComparison.OrdinalIgnoreCase) &&
            req.RequestUri.AbsolutePath.Contains("/Party/RequestParty", StringComparison.OrdinalIgnoreCase))
        {
            LogCrashRestoreRequestPartyTuple(entry.RequestBody);
        }

        // ── Block match leave during crash restore ────────────────────────────
        // MCC cancels a queue either by deleting its SmartMatch ticket or by
        // leaving the associated CascadeMatchTicketSession.
        bool isSmartMatchDelete = req.Method == "DELETE" &&
            req.RequestUri.Host.EndsWith("smartmatch.xboxlive.com", StringComparison.OrdinalIgnoreCase);
        bool isTicketSessionLeave = req.Method == "PUT" &&
            req.RequestUri.Host.EndsWith("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase) &&
            req.RequestUri.AbsolutePath.Contains("/CascadeMatchTicketSession/sessions/", StringComparison.OrdinalIgnoreCase) &&
            IsMemberLeaveDocument(entry.RequestBody);
        if (isSmartMatchDelete)
            RunDualQueueHook(() => DualQueue.ObserveTicketDelete(req.RequestUri));
        if (isSmartMatchDelete || isTicketSessionLeave)
        {
            OnSmartMatchWaitCancelled?.Invoke(this, EventArgs.Empty);
        }

        // Cap 16 proved: on startup MCC sends {"members":{"me":null}} to
        // CascadeMatchmaking to leave any leftover match.  This removes the
        // player from MPSD BEFORE the rejoin check (which fires when the user
        // enters matchmaking — Dec 2022 update).
        //
        // Cap 17 proved: SetRequestBodyString() silently fails when the
        // original request is gzip-compressed — the proxy sends plaintext
        // with Content-Encoding: gzip still set, so MPSD ignores/rejects it.
        //
        // Fix: short-circuit with e.Ok() — return a fake 200 to MCC so it
        // thinks the leave succeeded, but NEVER forward the leave to MPSD.
        // Player stays in the match session → rejoin prompt appears when
        // the user queues for matchmaking.
        // BLOCK MATCH LEAVE: Intercept any session leave ("me":null) while blocking is enabled
        // This works for both match sessions (CascadeMatchmaking) and queue sessions (CascadeMatchTicketSession)
        bool isLeaveRequest = req.Method == "PUT" &&
                              req.RequestUri.Host.EndsWith("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase) &&
                              req.RequestUri.AbsolutePath.Contains("/sessions/", StringComparison.OrdinalIgnoreCase) &&
                              IsMemberLeaveDocument(entry.RequestBody);

        if (isLeaveRequest && !DualQueue.WasHandedOver(req.RequestUri))
        {
            if (TryRespondToProtectedReservationLeave(e, entry))
                return;

            Debug.WriteLine($"[LEAVE] Detected leave request. _blockMatchLeave={_blockMatchLeave}");
            bool isSavedAuthoritativeMatchLeave =
                _lastMatchSession is not null &&
                IsExactSessionDocumentPath(
                    req.RequestUri,
                    "CascadeMatchmaking",
                    _lastMatchSession.SessionName);

            if (_blockMatchLeave && isSavedAuthoritativeMatchLeave)
            {
                // Keep the leave local. When MCC has just read this match,
                // preserve that complete session document in the PUT response.
                // An empty object is not a valid HTTP 200 MPSD session response.
                RespondToBlockedMatchLeave(e, entry);
                RecordOwedMatchLeave(_lastMatchSession!);
                RejoinFixDiagnostics.Info(
                    "restore",
                    $"Blocked match-session leave for {_lastMatchSession!.SessionShort}; preserved authoritative roster membership during crash restore.");

                OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
                {
                    Method       = "BLOCK[MatchLeave]",
                    Url          = entry.Url,
                    Host         = entry.Host,
                    Path         = entry.Path,
                    RequestBody  = "Short-circuited leave PUT → fake 200 to MCC (never reached MPSD)",
                    StatusCode   = 200,
                    ResponseBody = $"Original body: {entry.RequestBody}",
                });

                return; // Skip ETag refresh, discovery, etc. — request is already handled
            }
        }

        // Stage the already-captured activation before awaiting the ETag refresh.
        // A request is not a confirmed match until MPSD accepts it.
        StageMatchSessionActivation(entry, matchActivationStamp);

        // ETag refresh: if MCC is PUTting a session document with a stale If-Match header,
        // silently do a fresh GET of the same URL, extract the current ETag, and swap it
        // in before the PUT reaches MPSD.  This converts a 412 Precondition Failed into a
        // 200, bypassing MCC's missing retry-on-412 logic at crash-rejoin time.
        if (IsSessionPutWithIfMatch(req))
            await RefreshETagAsync(e, req);

        // ── JIT crash restore — PASSIVE MODE ─────────────────────────────────
        // Phase A (JIT-Handle POST) and Phase B (JIT-PUT /members/me) are DISABLED.
        //
        // Capture 15 analysis proved:
        //   1. MCC never checks activity handles (zero GET /handles requests)
        //      → JIT-Handle POST was useless
        //   2. JIT-PUT overwrites the player's pre-crash connection GUID with a
        //      proxy-generated fake 20ms before MCC reads the session, potentially
        //      confusing MCC's rejoin state machine
        //   3. MPSD already returned the match session in discovery naturally
        //      (player was still an active member ~71s after crash)
        //
        // Passive mode: let MCC discover and read the match session with its
        // original pre-crash member state.  INJECT[Member] + FAKE[MatchPut]
        // still fire as fallbacks if the player was removed from the session.

        // Stash so OnBeforeResponseAsync can complete it
        e.UserData = entry;
        MatchmakingTrace.RequestStarted(entry);
    }

    /// <summary>Returns true for POST/PUT to known finite matchmaking endpoints.
    /// Captures PUT request bodies to session URLs so we can see what MCC writes
    /// (e.g., the 23-byte leave {"members":{"me":null}}, squad session properties, etc.).</summary>
    private static bool ShouldCaptureRequestBody(Titanium.Web.Proxy.Http.Request req) =>
        (req.Method == "POST" || req.Method == "PUT") &&
        ((req.RequestUri.Host.EndsWith("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase) &&
          (req.RequestUri.AbsolutePath.Contains("/handles", StringComparison.OrdinalIgnoreCase) ||
           req.RequestUri.AbsolutePath.Contains("/sessions/", StringComparison.OrdinalIgnoreCase))) ||
          req.RequestUri.Host.EndsWith("smartmatch.xboxlive.com", StringComparison.OrdinalIgnoreCase) ||
          (req.RequestUri.Host.EndsWith("playfabapi.com", StringComparison.OrdinalIgnoreCase) &&
           req.RequestUri.AbsolutePath.Contains("/Party/RequestParty", StringComparison.OrdinalIgnoreCase)));

    private static bool IsMemberLeaveDocument(string body)
    {
        if (string.IsNullOrWhiteSpace(body))
            return false;

        try
        {
            using var document = JsonDocument.Parse(body);
            return document.RootElement.TryGetProperty("members", out var members) &&
                members.ValueKind == JsonValueKind.Object &&
                members.TryGetProperty("me", out var me) &&
                me.ValueKind == JsonValueKind.Null;
        }
        catch (JsonException)
        {
            return false;
        }
    }

    private static void LogCrashRestoreRequestPartyTuple(string requestBody)
    {
        if (string.IsNullOrWhiteSpace(requestBody))
        {
            RejoinFixDiagnostics.Warn(
                "game-server",
                "Crash-restore RequestParty request body was unavailable; PlayFab linkage cannot be verified.");
            return;
        }

        try
        {
            using var document = JsonDocument.Parse(requestBody);
            JsonElement root = document.RootElement;
            string partyId = root.TryGetProperty("PartyId", out var partyIdElement)
                ? partyIdElement.GetString() ?? ""
                : "";
            string version = root.TryGetProperty("Version", out var versionElement)
                ? versionElement.GetString() ?? ""
                : "";
            bool hasSessionCookie = root.TryGetProperty("SessionCookie", out var cookieElement) &&
                cookieElement.ValueKind == JsonValueKind.String &&
                !string.IsNullOrWhiteSpace(cookieElement.GetString());
            string preferredRegions = root.TryGetProperty("PreferredRegions", out var regionsElement) &&
                regionsElement.ValueKind == JsonValueKind.Array
                    ? string.Join(',', regionsElement.EnumerateArray()
                        .Where(region => region.ValueKind == JsonValueKind.String)
                        .Select(region => region.GetString())
                        .Where(region => !string.IsNullOrWhiteSpace(region)))
                    : "";

            RejoinFixDiagnostics.Info(
                "game-server",
                $"Observed crash-restore RequestParty request party={partyId} version={version} sessionCookie={(hasSessionCookie ? "present" : "missing")} preferredRegions={preferredRegions}.");
        }
        catch (JsonException ex)
        {
            RejoinFixDiagnostics.Warn(
                "game-server",
                $"Crash-restore RequestParty request body was invalid JSON: {ex.Message}");
        }
    }


    private static bool IsExactSessionDocumentPath(Uri uri, string templateName, string sessionName)
    {
        var segments = uri.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries);
        for (int index = 0; index + 3 < segments.Length; index++)
        {
            if (segments[index].Equals("sessionTemplates", StringComparison.OrdinalIgnoreCase) &&
                segments[index + 1].Equals(templateName, StringComparison.OrdinalIgnoreCase) &&
                segments[index + 2].Equals("sessions", StringComparison.OrdinalIgnoreCase) &&
                segments[index + 3].Equals(sessionName, StringComparison.OrdinalIgnoreCase) &&
                index + 4 == segments.Length)
            {
                return true;
            }
        }

        return false;
    }

    private static void ReadDiscoveryMatchState(
        string body,
        string sessionName,
        string playerXuid,
        out bool matchFound,
        out bool playerFoundForMatch)
    {
        matchFound = false;
        playerFoundForMatch = false;

        try
        {
            using var document = JsonDocument.Parse(body);
            if (!document.RootElement.TryGetProperty("results", out var results) ||
                results.ValueKind != JsonValueKind.Array)
            {
                return;
            }

            foreach (var result in results.EnumerateArray())
            {
                if (!result.TryGetProperty("sessionRef", out var sessionRef) ||
                    !sessionRef.TryGetProperty("name", out var name) ||
                    !string.Equals(name.GetString(), sessionName, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                matchFound = true;
                if (result.TryGetProperty("xuid", out var xuid) &&
                    string.Equals(xuid.GetString(), playerXuid, StringComparison.Ordinal))
                {
                    playerFoundForMatch = true;
                }
            }
        }
        catch (JsonException)
        {
        }
    }

    private static string ShortServerId(string serverId) =>
        string.IsNullOrWhiteSpace(serverId)
            ? "unknown"
            : serverId.Length <= 13
                ? serverId
                : $"{serverId[..13]}...";

    private static bool TryParsePlayFabGameServer(string body, out GameServerInfo serverInfo)
    {
        serverInfo = new GameServerInfo();

        if (!body.Contains("IPV4Address", StringComparison.OrdinalIgnoreCase) &&
            !body.Contains("ipv4Address", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        using var doc = JsonDocument.Parse(body);
        if (!TryFindGameServerElement(doc.RootElement, out var data))
            return false;

        serverInfo = new GameServerInfo
        {
            PartyId = GetStringProperty(data, "PartyId", "partyId"),
            ServerId = GetStringProperty(data, "ServerId", "serverId"),
            VmId = GetStringProperty(data, "VmId", "vmId"),
            IPv4Address = GetStringProperty(data, "IPV4Address", "ipv4Address"),
            FQDN = GetStringProperty(data, "FQDN", "fqdn"),
            Region = GetStringProperty(data, "Region", "region"),
            State = GetStringProperty(data, "State", "state"),
            BuildId = GetStringProperty(data, "BuildId", "buildId"),
            DTLSCertificateSHA2Thumbprint = GetStringProperty(data, "DTLSCertificateSHA2Thumbprint", "dtlsCertificateSHA2Thumbprint"),
            CachedAt = DateTime.UtcNow
        };

        if (TryGetPropertyAnyCase(data, out var ports, "Ports", "ports") &&
            ports.ValueKind == JsonValueKind.Array)
        {
            foreach (var port in ports.EnumerateArray())
            {
                serverInfo.Ports.Add(new GameServerPort
                {
                    Name = GetStringProperty(port, "Name", "name"),
                    Num = GetIntProperty(port, "Num", "num"),
                    Protocol = GetStringProperty(port, "Protocol", "protocol")
                });
            }
        }

        return !string.IsNullOrWhiteSpace(serverInfo.IPv4Address);
    }

    private static bool TryFindGameServerElement(JsonElement element, out JsonElement serverElement)
    {
        if (element.ValueKind == JsonValueKind.Object)
        {
            if (TryGetPropertyAnyCase(element, out _, "IPV4Address", "ipv4Address"))
            {
                serverElement = element;
                return true;
            }

            if (TryGetPropertyAnyCase(element, out var data, "data") &&
                TryFindGameServerElement(data, out serverElement))
            {
                return true;
            }

            foreach (var property in element.EnumerateObject())
            {
                if (TryFindGameServerElement(property.Value, out serverElement))
                    return true;
            }
        }
        else if (element.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in element.EnumerateArray())
            {
                if (TryFindGameServerElement(item, out serverElement))
                    return true;
            }
        }

        serverElement = default;
        return false;
    }

    private void ObserveNetworkRegionLatencies(string body, string source)
    {
        if (!body.Contains("\"members\"", StringComparison.OrdinalIgnoreCase) &&
            !body.Contains("serverMeasurements", StringComparison.OrdinalIgnoreCase))
            return;

        try
        {
            using var doc = JsonDocument.Parse(body);
            ObserveMatchmakingPlayerPings(doc.RootElement, source);

            if (!body.Contains("serverMeasurements", StringComparison.OrdinalIgnoreCase))
                return;

            if (!TryFindBestNetworkRegionLatency(doc.RootElement, out var best))
                return;

            bool changed = _bestNetworkRegionLatency is null
                || !string.Equals(_bestNetworkRegionLatency.Region, best.Region, StringComparison.OrdinalIgnoreCase)
                || _bestNetworkRegionLatency.LatencyMs != best.LatencyMs;

            _bestNetworkRegionLatency = best;

            if (!changed)
                return;

            RejoinFixDiagnostics.Info("network", $"Best MCC network region is {best.Region} ({best.LatencyMs} ms) via {source}.");
            OnNetworkRegionLatencyChanged?.Invoke(this, best);
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("network", $"Failed to parse MCC network region measurements from {source}: {ex.Message}");
        }
    }

    private void ObserveMatchmakingPlayerPings(JsonElement root, string source)
    {
        var observed = new List<MatchmakingPlayerPing>();
        FindMatchmakingPlayerPings(root, observed);

        if (observed.Count == 0)
            return;

        var nextPings = new Dictionary<string, MatchmakingPlayerPing>(StringComparer.OrdinalIgnoreCase);
        foreach (var ping in observed)
        {
            ping.Xuid = NormalizeXuid(ping.Xuid);
            if (string.IsNullOrWhiteSpace(ping.Xuid))
                continue;

            // An MPSD document commonly contains the same member in several nested
            // objects.  Some copies only contain measurements while another holds
            // identity/group data.  Merge every copy instead of letting the last,
            // often sparse, occurrence erase a gamertag or squad discovered earlier.
            if (nextPings.TryGetValue(ping.Xuid, out var observedEarlier))
                MergeMatchmakingPlayerPing(ping, observedEarlier);

            if (_matchmakingPlayerPings.TryGetValue(ping.Xuid, out var existing))
                MergeMatchmakingPlayerPing(ping, existing);

            nextPings[ping.Xuid] = ping;
        }

        PreserveRecentLobbyPingsForPartialObservation(nextPings, source);

        bool changed = _matchmakingPlayerPings.Count != nextPings.Count ||
            nextPings.Any(kvp =>
                !_matchmakingPlayerPings.TryGetValue(kvp.Key, out var existing) ||
                !string.Equals(existing.Region, kvp.Value.Region, StringComparison.OrdinalIgnoreCase) ||
                existing.LatencyMs != kvp.Value.LatencyMs ||
                !string.Equals(existing.Gamertag, kvp.Value.Gamertag, StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(existing.Team, kvp.Value.Team, StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(existing.SquadId, kvp.Value.SquadId, StringComparison.OrdinalIgnoreCase) ||
                existing.AverageGroupSkillPercentile != kvp.Value.AverageGroupSkillPercentile);

        _matchmakingPlayerPings.Clear();
        foreach (var kvp in nextPings)
            _matchmakingPlayerPings[kvp.Key] = kvp.Value;

        if (!changed)
            return;

        var snapshot = _matchmakingPlayerPings.Values
            .OrderBy(p => p.Gamertag)
            .ThenBy(p => p.Xuid)
            .ToList();

        RejoinFixDiagnostics.Info("network", $"Observed current lobby members for {snapshot.Count} players via {source}.");
        PersistMatchmakingPlayerPings(snapshot, source);
        OnMatchmakingPlayerPingsObserved?.Invoke(this, snapshot);
    }

    private static void MergeMatchmakingPlayerPing(
        MatchmakingPlayerPing target,
        MatchmakingPlayerPing fallback)
    {
        if (string.IsNullOrWhiteSpace(target.Region))
            target.Region = fallback.Region;
        if (target.LatencyMs <= 0)
            target.LatencyMs = fallback.LatencyMs;
        if (string.IsNullOrWhiteSpace(target.Gamertag))
            target.Gamertag = fallback.Gamertag;
        if (string.IsNullOrWhiteSpace(target.Team))
            target.Team = fallback.Team;
        if (string.IsNullOrWhiteSpace(target.SquadId))
            target.SquadId = fallback.SquadId;
        if (!target.AverageGroupSkillPercentile.HasValue)
            target.AverageGroupSkillPercentile = fallback.AverageGroupSkillPercentile;
    }

    private static string NormalizeXuid(string xuid)
    {
        if (string.IsNullOrWhiteSpace(xuid))
            return "";

        string trimmed = xuid.Trim();
        if (!trimmed.StartsWith("0x", StringComparison.OrdinalIgnoreCase))
            return trimmed;

        return ulong.TryParse(
                trimmed[2..],
                System.Globalization.NumberStyles.HexNumber,
                System.Globalization.CultureInfo.InvariantCulture,
                out ulong value)
            ? value.ToString(System.Globalization.CultureInfo.InvariantCulture)
            : trimmed;
    }

    private void PreserveRecentLobbyPingsForPartialObservation(
        Dictionary<string, MatchmakingPlayerPing> nextPings,
        string source)
    {
        if (nextPings.Count == 0 || nextPings.Count >= _matchmakingPlayerPings.Count)
            return;

        bool looksPartialRefresh = source.Contains("squad", StringComparison.OrdinalIgnoreCase) ||
            nextPings.Keys.All(xuid => _matchmakingPlayerPings.ContainsKey(xuid));
        if (!looksPartialRefresh)
            return;

        var cutoff = DateTime.UtcNow - TimeSpan.FromMinutes(10);
        foreach (var existing in _matchmakingPlayerPings.Values)
        {
            if (nextPings.ContainsKey(existing.Xuid) || existing.ObservedAt < cutoff)
                continue;

            nextPings[existing.Xuid] = existing;
        }
    }

    private void ClearMatchmakingPlayerPings(string reason)
    {
        if (_matchmakingPlayerPings.Count == 0)
            return;

        if (ShouldPreserveLobbyPingsDuringActiveGame(reason))
        {
            RejoinFixDiagnostics.Info("network", $"Ignored current lobby clear during active game: {reason}.");
            return;
        }

        _matchmakingPlayerPings.Clear();
        RejoinFixDiagnostics.Info("network", $"Cleared current lobby members: {reason}.");
        PersistMatchmakingPlayerPings(Array.Empty<MatchmakingPlayerPing>(), reason);
        OnMatchmakingPlayerPingsObserved?.Invoke(this, Array.Empty<MatchmakingPlayerPing>());
    }

    private bool ShouldPreserveLobbyPingsDuringActiveGame(string reason)
    {
        if (!reason.Contains("unconnected squad", StringComparison.OrdinalIgnoreCase))
            return false;

        if (_currentObservedGameServerInfo is null ||
            string.IsNullOrWhiteSpace(_currentObservedGameServerInfo.IPv4Address) ||
            _currentObservedGameServerInfo.CachedAt < DateTime.UtcNow - TimeSpan.FromMinutes(30))
        {
            return false;
        }

        return _matchmakingPlayerPings.Values.Any(p =>
            p.ObservedAt >= DateTime.UtcNow - TimeSpan.FromMinutes(10));
    }

    private static void PersistMatchmakingPlayerPings(IReadOnlyList<MatchmakingPlayerPing> snapshot, string source)
    {
        try
        {
            RejoinFixPaths.EnsureRootDirectory();
            File.WriteAllText(
                RejoinFixPaths.LastMatchmakingPingsFile,
                JsonSerializer.Serialize(snapshot, new JsonSerializerOptions { WriteIndented = true }));
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("network", $"Failed to persist matchmaking ping snapshot: {ex.Message}");
        }

        foreach (var ping in snapshot)
        {
            string name = string.IsNullOrWhiteSpace(ping.Gamertag)
                ? ShortXuid(ping.Xuid)
                : ping.Gamertag;
            RejoinFixDiagnostics.Info(
                "network",
                $"LOBBY {name} ({ShortXuid(ping.Xuid)}) team={FormatTeamForLog(ping.Team)} squad={FormatSquadForLog(ping.SquadId)} {FormatRegionForLog(ping.Region)} | {ping.DisplayPing} ms via {source}");
        }
    }

    private static string TruncateForLog(string value, int maxLength) =>
        string.IsNullOrEmpty(value) || value.Length <= maxLength
            ? value
            : value[..maxLength] + "...";

    private static string FormatTeamForLog(string team) =>
        string.IsNullOrWhiteSpace(team) ? "?" : team.Trim();

    private static string FormatSquadForLog(string squadId) =>
        string.IsNullOrWhiteSpace(squadId) ? "?" : ShortSquadId(squadId);

    private static string ShortSquadId(string squadId)
    {
        if (string.IsNullOrWhiteSpace(squadId))
            return "unknown";

        var trimmed = squadId.Trim();
        return trimmed.Length <= 8 ? trimmed : $"...{trimmed[^8..]}";
    }

    private static string ShortXuid(string xuid)
    {
        if (string.IsNullOrWhiteSpace(xuid))
            return "unknown";

        var trimmed = xuid.Trim();
        return trimmed.Length <= 8 ? trimmed : $"...{trimmed[^8..]}";
    }

    private static string FormatRegionForLog(string region)
    {
        if (string.IsNullOrWhiteSpace(region))
            return "Unknown";

        var known = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["WestUs"] = "West US",
            ["SouthCentralUs"] = "South Central US",
            ["CentralUs"] = "Central US",
            ["NorthCentralUs"] = "North Central US",
            ["EastUs"] = "East US",
            ["EastUs2"] = "East US 2",
            ["BrazilSouth"] = "Brazil South",
            ["NorthEurope"] = "North Europe",
            ["WestEurope"] = "West Europe",
            ["SoutheastAsia"] = "Southeast Asia",
            ["EastAsia"] = "East Asia",
            ["JapanWest"] = "Japan West",
            ["JapanEast"] = "Japan East",
            ["AustraliaSoutheast"] = "Australia Southeast",
            ["AustraliaEast"] = "Australia East"
        };

        if (known.TryGetValue(region.Trim(), out var label))
            return label;

        var spaced = System.Text.RegularExpressions.Regex.Replace(
            region.Trim(),
            "([a-z])([A-Z0-9])",
            "$1 $2");
        return spaced.ToUpperInvariant() == spaced
            ? spaced
            : System.Globalization.CultureInfo.CurrentCulture.TextInfo.ToTitleCase(spaced);
    }

    private static void FindMatchmakingPlayerPings(JsonElement element, List<MatchmakingPlayerPing> pings)
    {
        if (element.ValueKind == JsonValueKind.Object)
        {
            foreach (var property in element.EnumerateObject())
            {
                if (property.NameEquals("members") && property.Value.ValueKind == JsonValueKind.Object)
                {
                    foreach (var member in property.Value.EnumerateObject())
                    {
                        if (TryParseMatchmakingPlayerPing(member.Value, member.Name, out var ping))
                            pings.Add(ping);
                    }
                }

                FindMatchmakingPlayerPings(property.Value, pings);
            }
        }
        else if (element.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in element.EnumerateArray())
                FindMatchmakingPlayerPings(item, pings);
        }
    }

    private static bool TryParseMatchmakingPlayerPing(JsonElement member, string memberKey, out MatchmakingPlayerPing ping)
    {
        ping = new MatchmakingPlayerPing();

        if (member.ValueKind != JsonValueKind.Object)
            return false;

        string xuid = FindStringPropertyRecursive(member, "xuid", "Xuid", "xboxUserId", "XboxUserId");
        if (string.IsNullOrWhiteSpace(xuid) && LooksLikeSessionMemberXuid(memberKey))
            xuid = memberKey;
        string gamertag = FindStringPropertyRecursive(member, "gamertag", "Gamertag", "gamerTag", "GamerTag");
        if (string.IsNullOrWhiteSpace(xuid) && string.IsNullOrWhiteSpace(gamertag))
            return false;

        TryFindBestNetworkRegionLatency(member, out var best);

        ping = new MatchmakingPlayerPing
        {
            Xuid = xuid,
            Gamertag = gamertag,
            Team = FindStringPropertyRecursive(member, "initialTeam", "InitialTeam", "team", "Team", "teamId", "TeamId"),
            SquadId = FindStringPropertyRecursive(member, "squadId", "SquadId", "squadID", "SquadID", "partySquadId", "PartySquadId", "groupId", "GroupId"),
            Region = best.Region,
            LatencyMs = best.LatencyMs,
            AverageGroupSkillPercentile = FindNullableDoublePropertyRecursive(
                member,
                "AverageGroupSkillPercentile",
                "averageGroupSkillPercentile"),
            ObservedAt = DateTime.UtcNow
        };

        return true;
    }

    private static bool LooksLikeSessionMemberXuid(string value)
    {
        if (string.IsNullOrWhiteSpace(value) || value.Equals("me", StringComparison.OrdinalIgnoreCase))
            return false;

        string trimmed = value.Trim();
        if (trimmed.StartsWith("0x", StringComparison.OrdinalIgnoreCase))
            return trimmed.Length > 2 &&
                   trimmed[2..].All(Uri.IsHexDigit);

        return trimmed.Length >= 12 && trimmed.All(char.IsDigit);
    }

    private static bool TryFindBestNetworkRegionLatency(JsonElement element, out NetworkRegionLatency best)
    {
        NetworkRegionLatency? result = null;
        FindBestNetworkRegionLatency(element, ref result);
        best = result ?? new NetworkRegionLatency();
        return result is not null;
    }

    private static void FindBestNetworkRegionLatency(JsonElement element, ref NetworkRegionLatency? best)
    {
        if (element.ValueKind == JsonValueKind.Object)
        {
            foreach (var property in element.EnumerateObject())
            {
                if (property.NameEquals("serverMeasurements") &&
                    property.Value.ValueKind == JsonValueKind.Object)
                {
                    foreach (var region in property.Value.EnumerateObject())
                    {
                        if (TryReadRegionLatency(region.Value, out int latencyMs) &&
                            latencyMs >= 0 &&
                            (best is null || latencyMs < best.LatencyMs))
                        {
                            best = new NetworkRegionLatency
                            {
                                Region = region.Name,
                                LatencyMs = latencyMs,
                                ObservedAt = DateTime.UtcNow
                            };
                        }
                    }
                }

                FindBestNetworkRegionLatency(property.Value, ref best);
            }
        }
        else if (element.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in element.EnumerateArray())
                FindBestNetworkRegionLatency(item, ref best);
        }
    }

    private static bool TryReadRegionLatency(JsonElement element, out int latencyMs)
    {
        latencyMs = 0;

        if (element.ValueKind == JsonValueKind.Number)
            return element.TryGetInt32(out latencyMs);

        if (element.ValueKind == JsonValueKind.Object &&
            TryGetPropertyAnyCase(element, out var latency, "latency", "Latency", "latencyMs", "LatencyMs"))
        {
            if (latency.ValueKind == JsonValueKind.Number)
                return latency.TryGetInt32(out latencyMs);

            if (latency.ValueKind == JsonValueKind.String)
                return int.TryParse(latency.GetString(), out latencyMs);
        }

        return false;
    }

    private static string FindStringPropertyRecursive(JsonElement element, params string[] names)
    {
        if (element.ValueKind == JsonValueKind.Object)
        {
            foreach (var property in element.EnumerateObject())
            {
                if (names.Any(name => string.Equals(name, property.Name, StringComparison.OrdinalIgnoreCase)) &&
                    property.Value.ValueKind == JsonValueKind.String)
                {
                    return property.Value.GetString() ?? "";
                }
                if (names.Any(name => string.Equals(name, property.Name, StringComparison.OrdinalIgnoreCase)) &&
                    property.Value.ValueKind == JsonValueKind.Number)
                {
                    return property.Value.GetRawText();
                }

                var nested = FindStringPropertyRecursive(property.Value, names);
                if (!string.IsNullOrWhiteSpace(nested))
                    return nested;
            }
        }
        else if (element.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in element.EnumerateArray())
            {
                var nested = FindStringPropertyRecursive(item, names);
                if (!string.IsNullOrWhiteSpace(nested))
                    return nested;
            }
        }

        return "";
    }

    private static double? FindNullableDoublePropertyRecursive(JsonElement element, params string[] names)
    {
        if (element.ValueKind == JsonValueKind.Object)
        {
            foreach (var property in element.EnumerateObject())
            {
                if (names.Any(name => string.Equals(name, property.Name, StringComparison.OrdinalIgnoreCase)))
                {
                    if (property.Value.ValueKind == JsonValueKind.Number &&
                        property.Value.TryGetDouble(out double number))
                    {
                        return number;
                    }

                    if (property.Value.ValueKind == JsonValueKind.String &&
                        double.TryParse(
                            property.Value.GetString(),
                            System.Globalization.NumberStyles.Float,
                            System.Globalization.CultureInfo.InvariantCulture,
                            out double parsed))
                    {
                        return parsed;
                    }
                }

                var nested = FindNullableDoublePropertyRecursive(property.Value, names);
                if (nested.HasValue)
                    return nested;
            }
        }
        else if (element.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in element.EnumerateArray())
            {
                var nested = FindNullableDoublePropertyRecursive(item, names);
                if (nested.HasValue)
                    return nested;
            }
        }

        return null;
    }

    private static bool TryGetPropertyAnyCase(JsonElement element, out JsonElement value, params string[] names)
    {
        foreach (var name in names)
        {
            if (element.ValueKind == JsonValueKind.Object && element.TryGetProperty(name, out value))
                return true;
        }

        if (element.ValueKind == JsonValueKind.Object)
        {
            foreach (var property in element.EnumerateObject())
            {
                if (names.Any(name => string.Equals(name, property.Name, StringComparison.OrdinalIgnoreCase)))
                {
                    value = property.Value;
                    return true;
                }
            }
        }

        value = default;
        return false;
    }

    private static string GetStringProperty(JsonElement element, params string[] names) =>
        TryGetPropertyAnyCase(element, out var value, names) && value.ValueKind == JsonValueKind.String
            ? value.GetString() ?? ""
            : "";

    private static int GetIntProperty(JsonElement element, params string[] names)
    {
        if (!TryGetPropertyAnyCase(element, out var value, names))
            return 0;

        if (value.ValueKind == JsonValueKind.Number && value.TryGetInt32(out int result))
            return result;

        return value.ValueKind == JsonValueKind.String && int.TryParse(value.GetString(), out result)
            ? result
            : 0;
    }

    /// <summary>
    /// Returns true when MCC is PUTting a session DOCUMENT (not a /members/ sub-resource)
    /// and has included an If-Match header — the condition that triggers MPSD 412 replies
    /// when the ETag went stale during MCC's 40-second startup sequence.
    /// "If-Match: *" is left alone: it accepts any version, so it cannot go stale. Replacing it with one
    /// version made Xbox refuse the join (412) whenever another player joined in the same instant.
    /// </summary>
    private static bool IsSessionPutWithIfMatch(Titanium.Web.Proxy.Http.Request req)
    {
        if (req.Method != "PUT") return false;
        if (!req.RequestUri.Host.EndsWith("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase)) return false;
        var path = req.RequestUri.AbsolutePath;
        if (!path.Contains("/sessions/",      StringComparison.OrdinalIgnoreCase)) return false;
        if ( path.Contains("/members/",       StringComparison.OrdinalIgnoreCase)) return false; // member sub-resource, not session doc
        foreach (var h in req.Headers)
            if (h.Name.Equals("If-Match", StringComparison.OrdinalIgnoreCase)) return h.Value.Trim() != "*";
        return false;
    }

    /// <summary>
    /// Performs a fresh GET of the MPSD session URL, extracts the current ETag, and
    /// replaces the stale If-Match value in MCC's outgoing PUT.  All of this happens
    /// BEFORE Titanium forwards the PUT to MPSD — the game sees a 200 instead of 412.
    /// Logs a synthetic "GET[ETag↑]" capture entry so the intervention is visible in the UI.
    /// Best-effort: any failure leaves the original PUT headers untouched.
    /// </summary>
    private async Task RefreshETagAsync(SessionEventArgs e, Titanium.Web.Proxy.Http.Request req)
    {
        var sessionUrl = req.Url;

        // Stash the stale ETag for the log entry
        string oldEtag = "";
        foreach (var h in req.Headers)
            if (h.Name.Equals("If-Match", StringComparison.OrdinalIgnoreCase))
                { oldEtag = h.Value; break; }

        try
        {
            // Fresh GET — proxy-bypassing so we don't re-intercept ourselves
            using var getReq = new HttpRequestMessage(HttpMethod.Get, sessionUrl);
            foreach (var h in req.Headers)
                if (h.Name.StartsWith("x-",        StringComparison.OrdinalIgnoreCase) ||
                    h.Name.Equals("Authorization", StringComparison.OrdinalIgnoreCase))
                    getReq.Headers.TryAddWithoutValidation(h.Name, h.Value);

            using var getResp = await _refreshClient.SendAsync(getReq);
            int getCode = (int)getResp.StatusCode;

            // Pull the ETag from the standard response header
            string freshEtag = getResp.Headers.ETag?.Tag ?? "";

            // Emit a synthetic capture entry so the user can see the intervention
            OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
            {
                Method       = "GET[ETag↑]",
                Url          = sessionUrl,
                Host         = req.RequestUri.Host,
                Path         = req.RequestUri.PathAndQuery,
                RequestBody  = $"ETag refresh before PUT\nold If-Match: {oldEtag}",
                StatusCode   = getCode,
                ResponseBody = string.IsNullOrEmpty(freshEtag)
                    ? "[no ETag in response — PUT forwarded unmodified]"
                    : $"fresh ETag: {freshEtag}\ninjected into PUT If-Match header",
            });

            if (string.IsNullOrEmpty(freshEtag) || !getResp.IsSuccessStatusCode) return;

            // Swap the stale ETag for the current one in MCC's outgoing PUT
            req.Headers.RemoveHeader("If-Match");
            req.Headers.AddHeader("If-Match", freshEtag);
        }
        catch (Exception ex)
        {
            // Never break the proxy — log the failure and let the original PUT go through
            OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
            {
                Method       = "GET[ETag↑]",
                Url          = sessionUrl,
                Host         = req.RequestUri.Host,
                Path         = req.RequestUri.PathAndQuery,
                RequestBody  = $"ETag refresh failed\nold If-Match: {oldEtag}",
                StatusCode   = 0,
                ResponseBody = ex.Message,
            });
        }
    }

    /// <summary>Decompresses gzip bytes for display. Falls back to UTF-8 decode if not gzip.</summary>
    private static string TryDecompressGzip(byte[] data, string? contentEncoding)
    {
        try
        {
            if (string.Equals(contentEncoding, "gzip", StringComparison.OrdinalIgnoreCase))
            {
                using var ms = new MemoryStream(data);
                using var gz = new GZipStream(ms, CompressionMode.Decompress);
                using var sr = new StreamReader(gz, System.Text.Encoding.UTF8);
                return sr.ReadToEnd();
            }
            return System.Text.Encoding.UTF8.GetString(data);
        }
        catch
        {
            return $"[{data.Length} bytes — decode failed]";
        }
    }

    /// <summary>
    /// Parses a /handles POST body and writes the session reference + auth headers to
    /// %LocalAppData%\HaloMCCToolbox\RejoinFix\last-handle.json. Called synchronously before the
    /// response arrives so the data survives a game crash. Best-effort; never throws.
    /// </summary>
    private void PersistHandleToDisk(string bodyJson, Dictionary<string, string> requestHeaders)
    {
        try
        {
            using var doc  = JsonDocument.Parse(bodyJson);
            var       root = doc.RootElement;
            if (!root.TryGetProperty("sessionRef", out var refEl)) return;

            var info = new SavedHandleInfo
            {
                Scid         = refEl.TryGetProperty("scid",         out var scidEl) ? scidEl.GetString() ?? "" : "",
                TemplateName = refEl.TryGetProperty("templateName", out var tmEl)   ? tmEl.GetString()   ?? "" : "",
                SessionName  = refEl.TryGetProperty("name",         out var nameEl) ? nameEl.GetString() ?? "" : "",
                SavedAt      = DateTime.UtcNow,
                RequestHeaders = new Dictionary<string, string>(requestHeaders, StringComparer.OrdinalIgnoreCase),
            };

            if (string.IsNullOrEmpty(info.Scid) || string.IsNullOrEmpty(info.SessionName)) return;

            if (info.TemplateName.Equals("cascadesquadsession", StringComparison.OrdinalIgnoreCase))
            {
                RejoinSquadState? observedSquad = _lastSquadState;
                if (observedSquad is not null &&
                    string.Equals(observedSquad.SessionName, info.SessionName, StringComparison.OrdinalIgnoreCase))
                {
                    info.ObservedSquadMemberCount = observedSquad.MemberCount;
                    info.ObservedSquadSessionName = observedSquad.SessionName;
                }
            }

            if (_pendingCrashRestore &&
                ShouldKeepExistingSquadHandleDuringRestore(_lastSquadHandle, info))
            {
                RejoinFixDiagnostics.Warn(
                    "restore",
                    $"Kept saved party squad handle {_lastSquadHandle!.SessionShort}; ignored weaker post-crash handle {info.SessionShort} [{info.Mode.ToDisplayLabel()}].");
                return;
            }

            var dir  = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "HaloMCCToolbox", "RejoinFix");
            Directory.CreateDirectory(dir);
            File.WriteAllText(
                Path.Combine(dir, "last-handle.json"),
                JsonSerializer.Serialize(info, new JsonSerializerOptions { WriteIndented = true }));
            if (info.TemplateName.Equals("cascadesquadsession", StringComparison.OrdinalIgnoreCase))
                _lastSquadHandle = info;

            string modeSuffix = info.Mode == RejoinSessionMode.Unknown
                ? ""
                : $" [{info.Mode.ToDisplayLabel()}]";
            RejoinFixDiagnostics.Info("capture", $"Saved activity handle for {info.TemplateName}/{info.SessionShort}{modeSuffix}.");
        }
        catch
        {
            RejoinFixDiagnostics.Warn("capture", "Failed to save activity handle.");
        }
    }

    private MatchActivationRequestStamp? CaptureMatchActivationRequestStamp(string? method, Uri uri)
    {
        var segments = uri.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries);
        if (!string.Equals(method, "PUT", StringComparison.OrdinalIgnoreCase) ||
            !uri.Host.Equals("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase) ||
            segments.Length != 6 ||
            !segments[0].Equals("serviceconfigs", StringComparison.OrdinalIgnoreCase) ||
            !segments[2].Equals("sessionTemplates", StringComparison.OrdinalIgnoreCase) ||
            !segments[3].Equals("CascadeMatchmaking", StringComparison.OrdinalIgnoreCase) ||
            !segments[4].Equals("sessions", StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        lock (_matchActivationLock)
        {
            return _stopRequested
                ? null
                : new MatchActivationRequestStamp(_matchActivationGeneration, ++_matchActivationRequestSequence);
        }
    }

    private static bool IsMatchActivationDocument(string body)
    {
        try
        {
            using var document = JsonDocument.Parse(body);
            return document.RootElement.ValueKind == JsonValueKind.Object &&
                document.RootElement.TryGetProperty("members", out var members) &&
                members.ValueKind == JsonValueKind.Object &&
                members.TryGetProperty("me", out var me) &&
                me.ValueKind == JsonValueKind.Object &&
                me.TryGetProperty("properties", out var properties) &&
                properties.ValueKind == JsonValueKind.Object &&
                properties.TryGetProperty("system", out var system) &&
                system.ValueKind == JsonValueKind.Object &&
                system.TryGetProperty("active", out var active) &&
                active.ValueKind == JsonValueKind.True &&
                system.TryGetProperty("connection", out var connection) &&
                connection.ValueKind == JsonValueKind.String &&
                !string.IsNullOrWhiteSpace(connection.GetString());
        }
        catch (JsonException)
        {
            return false;
        }
    }

    private void StageMatchSessionActivation(ProxyCaptureEntry entry, MatchActivationRequestStamp? stamp)
    {
        if (stamp is null)
            return;

        lock (_matchActivationLock)
        {
            if (_stopRequested || stamp.Generation != _matchActivationGeneration)
                return;

            if (_pendingCrashRestore &&
                (_lastMatchSession is null ||
                 !IsDifferentMatchInSameService(entry.Url, _lastMatchSession) ||
                 !IsMatchActivationDocument(entry.RequestBody)))
            {
                // Keep the existing same-match, pre-latch GUID upgrade guard.
                // Only a real activation of a different match may be staged
                // during restore; it still requires an upstream success below.
                if (_lastMatchSession is not null)
                    PersistMatchSessionToDisk(entry.Url, entry.RequestHeaders, entry.RequestBody);
                return;
            }

            if (!IsMatchActivationDocument(entry.RequestBody))
                return;

            var activation = new PendingMatchActivation(
                stamp,
                entry.Url,
                new Dictionary<string, string>(entry.RequestHeaders, StringComparer.OrdinalIgnoreCase),
                entry.RequestBody,
                new SavedHandleInfo
                {
                    SavedAt = DateTime.UtcNow,
                    PlayerXuid = _playerXuid,
                    ObservedSquadMemberCount = _lastSquadState?.MemberCount ?? 0,
                    ObservedSquadSessionName = _lastSquadState?.SessionName ?? "",
                });
            _pendingMatchActivations.Add(entry, activation);

            // Protect a service-observed reservation while activation is being
            // retried. This is deliberately separate from the durable saved match:
            // a 412 must not select a restore target or delete the reserved seat.
            if (stamp.Sequence <= _lastConfirmedMatchActivationSequence ||
                (_protectedMatchReservation is { } newer && newer.Activation.Stamp.Sequence > stamp.Sequence))
                return;
            _protectedMatchReservation = null;
            var roster = _latestActivationRoster;
            if (roster is not null && roster.Generation == stamp.Generation &&
                string.Equals(roster.PlayerXuid, _playerXuid, StringComparison.Ordinal) &&
                DateTime.UtcNow - roster.ObservedAt <= TimeSpan.FromSeconds(30) &&
                IsExactRestoreMatchUrl(entry.Url, roster.Scid, roster.TemplateName, roster.SessionName))
                _protectedMatchReservation = new ProtectedMatchReservation(
                    activation, roster, DateTime.UtcNow.AddSeconds(30));
        }
    }

    private void ConfirmMatchSessionActivation(ProxyCaptureEntry entry, int upstreamStatusCode)
    {
        lock (_matchActivationLock)
        {
            if (!_pendingMatchActivations.TryGetValue(entry, out var activation))
                return;
            _pendingMatchActivations.Remove(entry);

            if (_stopRequested ||
                activation.Stamp.Generation != _matchActivationGeneration ||
                activation.Stamp.Sequence <= _lastConfirmedMatchActivationSequence)
            {
                return;
            }

            bool confirmedMatchTransition = _pendingCrashRestore &&
                _lastMatchSession is not null &&
                IsDifferentMatchInSameService(activation.Url, _lastMatchSession);
            if (_pendingCrashRestore && !confirmedMatchTransition)
                return;
            if (confirmedMatchTransition &&
                (string.IsNullOrWhiteSpace(activation.RequestContext.PlayerXuid) ||
                 !string.Equals(activation.RequestContext.PlayerXuid, _playerXuid, StringComparison.Ordinal)))
                return;

            if (upstreamStatusCode < 200 || upstreamStatusCode >= 300)
            {
                if (upstreamStatusCode != 412 &&
                    _protectedMatchReservation?.Activation.Stamp.Sequence == activation.Stamp.Sequence)
                    _protectedMatchReservation = null;
                RejoinFixDiagnostics.Warn("capture",
                    $"Match activation was not confirmed (HTTP {upstreamStatusCode}); kept the previously confirmed match.");
                return;
            }

            _lastConfirmedMatchActivationSequence = activation.Stamp.Sequence;
            if (_protectedMatchReservation is { } protection &&
                protection.Activation.Stamp.Sequence <= activation.Stamp.Sequence)
                _protectedMatchReservation = null;
            PersistMatchSessionToDisk(
                activation.Url, activation.RequestHeaders, activation.RequestBody, activation.RequestContext,
                confirmedMatchTransition);
        }
    }

    private static bool IsDifferentMatchInSameService(string url, SavedHandleInfo currentMatch)
    {
        string sessionName = TryGetSessionNameFromUrl(url);
        return !string.IsNullOrWhiteSpace(sessionName) &&
            !string.Equals(sessionName, currentMatch.SessionName, StringComparison.OrdinalIgnoreCase) &&
            IsExactRestoreMatchUrl(url, currentMatch.Scid, currentMatch.TemplateName, sessionName);
    }

    private MatchRosterReadStamp? CaptureMatchRosterReadStamp(string? method, Uri uri)
    {
        var segments = uri.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries);
        if (!string.Equals(method, "GET", StringComparison.OrdinalIgnoreCase) || segments.Length != 6 ||
            !IsExactRestoreMatchUrl(uri.AbsoluteUri, segments[1], "CascadeMatchmaking", segments[5]))
            return null;
        lock (_matchActivationLock)
            return _stopRequested || string.IsNullOrWhiteSpace(_playerXuid)
                ? null : new MatchRosterReadStamp(_matchActivationGeneration, _playerXuid);
    }

    private void CaptureMatchActivationRoster(ProxyCaptureEntry entry, int statusCode)
    {
        if (statusCode != 200 || !_matchRosterReads.TryGetValue(entry, out var stamp) ||
            string.IsNullOrWhiteSpace(entry.ResponseBody))
            return;
        try
        {
            using var document = JsonDocument.Parse(entry.ResponseBody);
            var root = document.RootElement;
            if (root.ValueKind != JsonValueKind.Object ||
                !root.TryGetProperty("constants", out var constants) || constants.ValueKind != JsonValueKind.Object ||
                !root.TryGetProperty("members", out var members) || members.ValueKind != JsonValueKind.Object)
                return;
            var segments = new Uri(entry.Url).AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries);
            lock (_matchActivationLock)
            {
                if (_stopRequested || stamp.Generation != _matchActivationGeneration ||
                    !string.Equals(stamp.PlayerXuid, _playerXuid, StringComparison.Ordinal))
                    return;
                // The saved match's restore GET may contain fallback members.
                // Only service reads outside that recovery path can establish
                // a reservation for a new activation.
                if (_pendingCrashRestore && _lastMatchSession is not null &&
                    IsExactRestoreMatchUrl(entry.Url, _lastMatchSession.Scid,
                        _lastMatchSession.TemplateName, _lastMatchSession.SessionName))
                    return;
                if (!MatchRosterContainsPlayer(entry.ResponseBody, stamp.PlayerXuid))
                {
                    if (_protectedMatchReservation is { } protection &&
                        IsExactRestoreMatchUrl(entry.Url, protection.Roster.Scid,
                            protection.Roster.TemplateName, protection.Roster.SessionName))
                        _protectedMatchReservation = null;
                    _latestActivationRoster = null;
                    return;
                }
                entry.ResponseHeaders.TryGetValue("ETag", out var etag);
                var roster = new MatchActivationRoster(stamp.Generation, stamp.PlayerXuid,
                    segments[1], segments[3], segments[5], entry.ResponseBody, etag ?? "", DateTime.UtcNow);
                _latestActivationRoster = roster;
                if (_protectedMatchReservation is { } current &&
                    IsExactRestoreMatchUrl(current.Activation.Url, roster.Scid, roster.TemplateName, roster.SessionName))
                    _protectedMatchReservation = current with { Roster = roster };
            }
        }
        catch (JsonException) { }
    }

    private bool TryRespondToProtectedReservationLeave(SessionEventArgs session, ProxyCaptureEntry entry)
    {
        lock (_matchActivationLock)
        {
            var protection = _protectedMatchReservation;
            if (protection is null)
                return false;
            var roster = protection.Roster;
            if (_stopRequested || protection.ExpiresAt <= DateTime.UtcNow ||
                roster.Generation != _matchActivationGeneration ||
                !string.Equals(roster.PlayerXuid, _playerXuid, StringComparison.Ordinal))
            {
                _protectedMatchReservation = null;
                return false;
            }
            if (!IsExactRestoreMatchUrl(entry.Url, roster.Scid, roster.TemplateName, roster.SessionName))
                return false;

            session.Ok(roster.Body);
            var headers = session.HttpClient.Response.Headers;
            headers.RemoveHeader("Content-Type");
            headers.AddHeader("Content-Type", "application/json");
            if (!string.IsNullOrEmpty(roster.ETag))
                headers.AddHeader("ETag", roster.ETag);
            entry.StatusCode = 200;
            entry.ResponseBody = roster.Body;
            entry.ResponseHeaders = new Dictionary<string, string>
            {
                ["Content-Type"] = "application/json", ["ETag"] = roster.ETag,
            };
            return true;
        }
    }

    private void InvalidatePendingMatchActivations()
    {
        lock (_matchActivationLock)
        {
            _matchActivationGeneration++;
            _lastConfirmedMatchActivationSequence = 0;
            _pendingMatchActivations.Clear();
            _matchRosterReads.Clear();
            _latestActivationRoster = null;
            _protectedMatchReservation = null;
        }
    }

    /// <summary>
    /// Saves a service-confirmed activation, or preserves the existing guarded
    /// same-match identity update during restore. Best-effort; never throws.
    /// </summary>
    private void PersistMatchSessionToDisk(
        string url,
        Dictionary<string, string> requestHeaders,
        string requestBody = "",
        SavedHandleInfo? requestContext = null,
        bool confirmedMatchTransition = false)
    {
        try
        {
            // URL: https://sessiondirectory.xboxlive.com/serviceconfigs/{scid}
            //      /sessionTemplates/CascadeMatchmaking/sessions/{name}
            var uri  = new Uri(url);
            var segs = uri.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries);

            // Expected segments: serviceconfigs / {scid} / sessionTemplates / CascadeMatchmaking / sessions / {name}
            string scid         = "";
            string templateName = "";
            string sessionName  = "";
            for (int i = 0; i < segs.Length; i++)
            {
                if (segs[i].Equals("serviceconfigs", StringComparison.OrdinalIgnoreCase) && i + 1 < segs.Length)
                    scid = segs[i + 1];
                if (segs[i].Equals("sessionTemplates", StringComparison.OrdinalIgnoreCase) && i + 1 < segs.Length)
                    templateName = segs[i + 1];
                if (segs[i].Equals("sessions", StringComparison.OrdinalIgnoreCase) && i + 1 < segs.Length)
                    sessionName = segs[i + 1];
            }

            if (string.IsNullOrEmpty(scid) || string.IsNullOrEmpty(sessionName)) return;

            // Extract connection GUID from request body if present
            // Format: {"members":{"me":{"properties":{"system":{"active":true,"connection":"<GUID>"}}}}}
            string connectionGuid = "";
            if (!string.IsNullOrEmpty(requestBody))
            {
                try
                {
                    using var doc = JsonDocument.Parse(requestBody);
                    var root = doc.RootElement;
                    if (root.TryGetProperty("members", out var members) &&
                        members.TryGetProperty("me", out var me) &&
                        me.TryGetProperty("properties", out var props) &&
                        props.TryGetProperty("system", out var sys) &&
                        sys.TryGetProperty("connection", out var conn))
                    {
                        connectionGuid = conn.GetString() ?? "";
                        Debug.WriteLine($"[SAVE-Match] Captured connection GUID: {connectionGuid}");
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"[SAVE-Match] Failed to extract connection GUID: {ex.Message}");
                }
            }

            var info = new SavedHandleInfo
            {
                Scid           = scid,
                TemplateName   = templateName,
                SessionName    = sessionName,
                SavedAt        = requestContext?.SavedAt ?? DateTime.UtcNow,
                ConnectionGuid = connectionGuid,
                PlayerXuid     = requestContext?.PlayerXuid ?? _playerXuid,
                RequestHeaders = new Dictionary<string, string>(requestHeaders, StringComparer.OrdinalIgnoreCase),
            };

            if (requestContext is not null)
            {
                info.ObservedSquadMemberCount = requestContext.ObservedSquadMemberCount;
                info.ObservedSquadSessionName = requestContext.ObservedSquadSessionName;
            }
            else if (_lastSquadState is not null)
            {
                info.ObservedSquadMemberCount = _lastSquadState.MemberCount;
                info.ObservedSquadSessionName = _lastSquadState.SessionName;
            }

            if (_lastMatchSession is not null &&
                string.Equals(_lastMatchSession.TemplateName, info.TemplateName, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(_lastMatchSession.SessionName, info.SessionName, StringComparison.OrdinalIgnoreCase))
            {
                if (string.IsNullOrWhiteSpace(info.ConnectionGuid) &&
                    !string.IsNullOrWhiteSpace(_lastMatchSession.ConnectionGuid))
                {
                    info.ConnectionGuid = _lastMatchSession.ConnectionGuid;
                }

                if (string.IsNullOrWhiteSpace(info.PlayerXuid) &&
                    !string.IsNullOrWhiteSpace(_lastMatchSession.PlayerXuid))
                {
                    info.PlayerXuid = _lastMatchSession.PlayerXuid;
                }

                bool preserveExistingSquadContext =
                    info.ObservedSquadMemberCount < _lastMatchSession.ObservedSquadMemberCount;

                if (preserveExistingSquadContext)
                {
                    info.ObservedSquadMemberCount = _lastMatchSession.ObservedSquadMemberCount;
                }

                if ((string.IsNullOrWhiteSpace(info.ObservedSquadSessionName) ||
                     preserveExistingSquadContext) &&
                    !string.IsNullOrWhiteSpace(_lastMatchSession.ObservedSquadSessionName))
                {
                    info.ObservedSquadSessionName = _lastMatchSession.ObservedSquadSessionName;
                }
            }

            if (_pendingCrashRestore &&
                _lastMatchSession is not null && !confirmedMatchTransition)
            {
                // A complete post-restart squad write owns the live identity.
                // Earlier match captures may only upgrade the same saved match.
                if (!_restoreIdentityLatched &&
                    string.Equals(_lastMatchSession.Scid, info.Scid, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(_lastMatchSession.TemplateName, info.TemplateName, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(_lastMatchSession.SessionName, info.SessionName, StringComparison.OrdinalIgnoreCase) &&
                    !string.IsNullOrWhiteSpace(info.ConnectionGuid) &&
                    !string.Equals(_lastMatchSession.ConnectionGuid, info.ConnectionGuid, StringComparison.OrdinalIgnoreCase))
                {
                    _lastMatchSession.ConnectionGuid = info.ConnectionGuid;
                    PersistSavedMatchSessionSnapshot(_lastMatchSession);
                    RejoinFixDiagnostics.Info("guid", $"Upgraded saved match session with replacement connection GUID from post-crash match touch: {info.ConnectionGuid}");
                }

                RejoinFixDiagnostics.Warn(
                    "restore",
                    $"Kept saved match session {_lastMatchSession.TemplateName}/{_lastMatchSession.SessionShort}; ignored post-crash match capture {info.TemplateName}/{info.SessionShort} (guid={info.ConnectionGuid}).");

                OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
                {
                    Method       = "KEEP[Match]",
                    Url          = url,
                    Host         = "sessiondirectory.xboxlive.com",
                    Path         = new Uri(url).AbsolutePath,
                    RequestBody  = "Crash restore is armed; preserved saved match context (GUID upgrades require the same match and no latched squad identity)",
                    StatusCode   = 0,
                    ResponseBody = $"Preserved {_lastMatchSession.TemplateName}/{_lastMatchSession.SessionShort}",
                });
                return;
            }

            var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "HaloMCCToolbox", "RejoinFix");
            Directory.CreateDirectory(dir);
            File.WriteAllText(
                Path.Combine(dir, "last-match-session.json"),
                JsonSerializer.Serialize(info, new JsonSerializerOptions { WriteIndented = true }));
            RejoinFixDiagnostics.Info("capture", $"Saved match session {info.TemplateName}/{info.SessionShort} (guid={info.ConnectionGuid}).");

            if (confirmedMatchTransition)
            {
                // The next match is now service-confirmed and persisted. Retire
                // only the old restore generation, without a CLEAR event that
                // could re-enable the firewall while entering the new game.
                _pendingCrashRestore = false;
                _pendingCrashRestoreStartedAt = DateTime.MinValue;
                _pendingCrashRestoreBoundaryAt = DateTime.MinValue;
                _jitHandleDone = false;
                _jitPutDone = false;
                _cachedInjectedMatchBody = null;
                _cachedInjectedMatchEtag = "";
                ClearGhostSessionMode();
                _gameServerRedirectionActive = false;
            }

            var previousMatchSession = _lastMatchSession;
            _lastMatchSession = info;
            PayOwedMatchLeaveAfterTransition(previousMatchSession, info, requestHeaders);
            // Arm protection as soon as the authoritative activation is confirmed.
            // Waiting for Process.Exited is too late for a clean MCC shutdown:
            // MCC can send its match leave before the watcher observes the exit.
            _blockMatchLeave = true;

            // Diagnostic: emit a synthetic entry so the capture log shows this fired
            OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
            {
                Method       = "SAVE[Match]",
                Url          = url,
                Host         = "sessiondirectory.xboxlive.com",
                Path         = new Uri(url).AbsolutePath,
                RequestBody  = $"template={templateName}  session={sessionName}",
                StatusCode   = 0,
                ResponseBody = $"Wrote last-match-session.json\n_lastMatchSession set",
            });

            OnMatchSessionSaved?.Invoke(this, EventArgs.Empty);
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("capture", $"Failed to save match session: {ex.Message}");
            // Log the failure so we can diagnose why the save didn't work
            OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
            {
                Method       = "SAVE[Match]",
                Url          = url,
                Host         = "sessiondirectory.xboxlive.com",
                Path         = "ERROR",
                RequestBody  = ex.GetType().Name,
                StatusCode   = 0,
                ResponseBody = ex.Message,
            });
        }
    }

    private static bool ShouldKeepExistingMatchSessionDuringRestore(SavedHandleInfo existing, SavedHandleInfo incoming)
    {
        if ((DateTime.UtcNow - existing.SavedAt).TotalMinutes > 30)
            return false;

        if (IsSavedMatchSessionMoreComplete(existing, incoming))
            return true;

        bool existingHasConnection = !string.IsNullOrWhiteSpace(existing.ConnectionGuid);
        bool incomingHasConnection = !string.IsNullOrWhiteSpace(incoming.ConnectionGuid);

        return existingHasConnection && !incomingHasConnection;
    }

    private static bool IsSavedMatchSessionMoreComplete(SavedHandleInfo left, SavedHandleInfo right) =>
        GetSavedMatchSessionCompletenessScore(left) > GetSavedMatchSessionCompletenessScore(right);

    private static bool IsBetterRestoreSource(SavedHandleInfo candidate, SavedHandleInfo current)
    {
        if (candidate.ObservedSquadMemberCount > current.ObservedSquadMemberCount)
            return true;

        if (candidate.ObservedSquadMemberCount < current.ObservedSquadMemberCount)
            return false;

        return IsSavedMatchSessionMoreComplete(candidate, current);
    }

    private static int GetSavedMatchSessionCompletenessScore(SavedHandleInfo info)
    {
        int score = 0;

        if (!string.IsNullOrWhiteSpace(info.Scid)) score++;
        if (!string.IsNullOrWhiteSpace(info.TemplateName)) score++;
        if (!string.IsNullOrWhiteSpace(info.SessionName)) score++;
        if (info.ObservedSquadMemberCount > 1) score += 5;
        else if (info.ObservedSquadMemberCount == 1) score++;
        if (!string.IsNullOrWhiteSpace(info.ConnectionGuid)) score += 4;
        if (!string.IsNullOrWhiteSpace(info.PlayerXuid)) score += 3;
        if (!string.IsNullOrWhiteSpace(info.SubscriptionId)) score += 2;
        if (info.RequestHeaders.ContainsKey("Authorization")) score += 2;
        if (info.RequestHeaders.ContainsKey("Signature")) score++;
        if (info.RequestHeaders.ContainsKey("If-Match")) score++;

        return score;
    }

    private static bool ShouldKeepExistingSquadHandleDuringRestore(SavedHandleInfo? existing, SavedHandleInfo incoming)
    {
        if (existing is null)
            return false;

        if (!IsSquadHandle(existing) || !IsSquadHandle(incoming))
            return false;

        if ((DateTime.UtcNow - existing.SavedAt).TotalMinutes > 30)
            return false;

        return existing.IsPartySquad && !incoming.IsPartySquad;
    }

    private static bool IsSquadHandle(SavedHandleInfo info) =>
        info.TemplateName.Equals("cascadesquadsession", StringComparison.OrdinalIgnoreCase);

    private void ObserveSquadSessionDocument(string url, string body, string source)
    {
        RejoinSquadState? nextState = null;
        int connectedCount = 0;
        bool observedMemberConnectionState = false;

        try
        {
            using var doc = JsonDocument.Parse(body);
            var root = doc.RootElement;

            int memberCount = 0;
            int acceptedCount = 0;
            int activeCount = 0;

            if (root.TryGetProperty("membersInfo", out var membersInfo))
            {
                if (membersInfo.TryGetProperty("count", out var countEl) && countEl.TryGetInt32(out var parsedCount))
                    memberCount = parsedCount;
                if (membersInfo.TryGetProperty("accepted", out var acceptedEl) && acceptedEl.TryGetInt32(out var parsedAccepted))
                    acceptedCount = parsedAccepted;
                if (membersInfo.TryGetProperty("active", out var activeEl) && activeEl.TryGetInt32(out var parsedActive))
                    activeCount = parsedActive;
            }

            if (memberCount == 0 &&
                root.TryGetProperty("members", out var members) &&
                members.ValueKind == JsonValueKind.Object)
            {
                memberCount = members.EnumerateObject().Count();
            }

            if (root.TryGetProperty("members", out var connectionMembers) &&
                connectionMembers.ValueKind == JsonValueKind.Object)
            {
                observedMemberConnectionState = true;
                connectedCount = connectionMembers.EnumerateObject()
                    .Count(member => !string.IsNullOrWhiteSpace(
                        FindStringPropertyRecursive(member.Value, "connection")));
            }

            if (memberCount <= 0)
                return;

            string sessionName = TryGetSessionNameFromUrl(url);
            if (string.IsNullOrWhiteSpace(sessionName))
                return;

            nextState = new RejoinSquadState
            {
                SessionName = sessionName,
                SavedAt = DateTime.UtcNow,
                MemberCount = memberCount,
                AcceptedCount = acceptedCount,
                ActiveCount = activeCount,
            };
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("squad", $"Failed to parse squad session document from {source}: {ex.Message}");
            return;
        }

        ArmCrashRestoreIfRestartSquadWriteDetected(nextState, source, observedMemberConnectionState, connectedCount);

        bool changed = _lastSquadState is null
            || !string.Equals(_lastSquadState.SessionName, nextState.SessionName, StringComparison.OrdinalIgnoreCase)
            || _lastSquadState.MemberCount != nextState.MemberCount
            || _lastSquadState.AcceptedCount != nextState.AcceptedCount
            || _lastSquadState.ActiveCount != nextState.ActiveCount;

        ArmCrashRestoreIfRestartSquadDetected(_lastSquadState, nextState, source);

        if (_pendingCrashRestore && ShouldKeepExistingSquadStateDuringRestore(_lastSquadState, nextState))
        {
            RejoinFixDiagnostics.Warn(
                "restore",
                $"Kept saved party squad state {_lastSquadState!.SessionName[..Math.Min(13, _lastSquadState.SessionName.Length)]}...; ignored weaker post-crash squad {nextState.SessionName[..Math.Min(13, nextState.SessionName.Length)]}... [{nextState.Mode.ToDisplayLabel()}].");
            return;
        }

        _lastSquadState = nextState;

        if (observedMemberConnectionState && connectedCount == 0)
            ClearMatchmakingPlayerPings($"observed unconnected squad via {source}");

        try
        {
            RejoinFixPaths.EnsureRootDirectory();
            File.WriteAllText(
                RejoinFixPaths.LastSquadStateFile,
                JsonSerializer.Serialize(nextState, new JsonSerializerOptions { WriteIndented = true }));
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("squad", $"Failed to persist squad state: {ex.Message}");
        }

        if (changed)
        {
            RejoinFixDiagnostics.Info(
                "squad",
                $"Observed {nextState.Mode.ToDisplayLabel()} squad state for {nextState.SessionName[..Math.Min(13, nextState.SessionName.Length)]}… ({nextState.MemberCount} members) via {source}.");
            OnRejoinContextChanged?.Invoke(this, EventArgs.Empty);
        }
    }

    private void ArmCrashRestoreIfRestartSquadWriteDetected(
        RejoinSquadState incoming,
        string source,
        bool observedMemberConnectionState,
        int connectedCount)
    {
        if (_pendingCrashRestore ||
            _lastMatchSession is null ||
            !source.Equals("request-put", StringComparison.OrdinalIgnoreCase) ||
            !observedMemberConnectionState ||
            connectedCount != 0)
        {
            return;
        }

        if ((DateTime.UtcNow - _lastMatchSession.SavedAt).TotalMinutes > CRASH_RESTORE_TIMEOUT_MINUTES)
            return;

        if (_lastSquadState is not null &&
            string.Equals(_lastSquadState.SessionName, incoming.SessionName, StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        SetPendingCrashRestore(_lastMatchSession);
        RejoinFixDiagnostics.Warn(
            "restore",
            $"Detected restart squad write {incoming.SessionName[..Math.Min(13, incoming.SessionName.Length)]}... [{incoming.Mode.ToDisplayLabel()}] with no live connection via {source}; armed crash restore for {_lastMatchSession.TemplateName}/{_lastMatchSession.SessionShort}.");
    }

    private void ArmCrashRestoreIfRestartSquadDetected(
        RejoinSquadState? existing,
        RejoinSquadState incoming,
        string source)
    {
        if (_pendingCrashRestore ||
            _lastMatchSession is null ||
            existing is null)
        {
            return;
        }

        if ((DateTime.UtcNow - _lastMatchSession.SavedAt).TotalMinutes > CRASH_RESTORE_TIMEOUT_MINUTES)
            return;

        bool newSquadAfterRecentMatch =
            existing.SavedAt <= _lastMatchSession.SavedAt &&
            incoming.SavedAt > _lastMatchSession.SavedAt &&
            !string.Equals(existing.SessionName, incoming.SessionName, StringComparison.OrdinalIgnoreCase);

        bool partyCollapsedToSolo =
            existing.Mode == RejoinSessionMode.Party &&
            incoming.Mode == RejoinSessionMode.Solo &&
            !string.Equals(existing.SessionName, incoming.SessionName, StringComparison.OrdinalIgnoreCase);

        if ((!newSquadAfterRecentMatch && !partyCollapsedToSolo) ||
            string.Equals(existing.SessionName, incoming.SessionName, StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        SetPendingCrashRestore(_lastMatchSession);
        RejoinFixDiagnostics.Warn(
            "restore",
            $"Inferred missed MCC restart from squad transition {existing.SessionName[..Math.Min(13, existing.SessionName.Length)]}... [{existing.Mode.ToDisplayLabel()}] -> {incoming.SessionName[..Math.Min(13, incoming.SessionName.Length)]}... [{incoming.Mode.ToDisplayLabel()}] via {source}; armed crash restore for {_lastMatchSession.TemplateName}/{_lastMatchSession.SessionShort}.");
    }

    private static bool ShouldKeepExistingSquadStateDuringRestore(RejoinSquadState? existing, RejoinSquadState incoming)
    {
        if (existing is null)
            return false;

        if ((DateTime.UtcNow - existing.SavedAt).TotalMinutes > 30)
            return false;

        return existing.Mode == RejoinSessionMode.Party && incoming.Mode != RejoinSessionMode.Party;
    }

    private static string TryGetSessionNameFromUrl(string url)
    {
        try
        {
            var uri = new Uri(url);
            var segs = uri.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < segs.Length; i++)
            {
                if (segs[i].Equals("sessions", StringComparison.OrdinalIgnoreCase) && i + 1 < segs.Length)
                    return segs[i + 1];
            }
        }
        catch
        {
        }

        return "";
    }

    /// <summary>Clears the in-memory match session (restore timeout or account switch).</summary>
    public void ClearSavedMatchSession()
    {
        lock (_matchActivationLock)
        {
            InvalidatePendingMatchActivations();
            _lastMatchSession = null;
            _pendingCrashRestore = false;
            _pendingCrashRestoreStartedAt = DateTime.MinValue;  // Reset timeout clock
            _pendingCrashRestoreBoundaryAt = DateTime.MinValue;
            _jitHandleDone = false;
            _jitPutDone = false;
            _blockMatchLeave = false;
            _owedMatchLeave = null;
            _cachedInjectedMatchBody = null;
            _cachedInjectedMatchEtag = "";
            ClearGhostSessionMode();  // Cancels any missing-member response wait.
        }
        RejoinFixDiagnostics.Info("capture", "Cleared saved match-session state.");
        OnCrashRestorePendingChanged?.Invoke(this, false);
    }

    /// <summary>
    /// Updates the live player identity from traffic. If MCC switches to a different
    /// account while the proxy stays running, clear stale rejoin state immediately so
    /// we never inject the old account into the new account's session flow.
    /// </summary>
    private void ObservePlayerXuid(string xuid)
    {
        if (string.IsNullOrWhiteSpace(xuid))
            return;

        bool changed = !string.Equals(_playerXuid, xuid, StringComparison.Ordinal);

        if (!string.IsNullOrEmpty(_playerXuid) &&
            !string.Equals(_playerXuid, xuid, StringComparison.Ordinal))
        {
            string previousXuid = _playerXuid;
            _lastSquadState = null;
            ClearSavedMatchSession();
            ClearGameServerRedirection();
            DeletePersistedRejoinState();
            RejoinFixDiagnostics.Warn("identity", $"Detected account switch ({previousXuid} -> {xuid}); cleared stale rejoin state.");

            OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
            {
                Method = "CLEAR[Identity]",
                Url = $"xuid://{xuid}",
                Host = "sessiondirectory.xboxlive.com",
                Path = "/sessions?xuid=changed",
                RequestBody = $"Detected account switch from {previousXuid} to {xuid}",
                StatusCode = 0,
                ResponseBody = "Cleared saved rejoin session, ghost mode, cached injection bodies, and persisted rejoin artifacts.",
            });
        }

        _playerXuid = xuid;

        // Persist identity with the restore snapshot so recovery does not depend
        // on MCC repeating GET /sessions?xuid=... after it restarts.
        if (_lastMatchSession is not null &&
            !string.Equals(_lastMatchSession.PlayerXuid, xuid, StringComparison.Ordinal))
        {
            _lastMatchSession.PlayerXuid = xuid;
            PersistSavedMatchSessionSnapshot(_lastMatchSession);
        }

        if (changed)
        {
            OnRejoinContextChanged?.Invoke(this, EventArgs.Empty);
            OnPlayerIdentityChanged?.Invoke(this, EventArgs.Empty);
        }
    }

    private static void DeletePersistedRejoinState()
    {
        static void TryDelete(string path)
        {
            try
            {
                if (File.Exists(path))
                    File.Delete(path);
            }
            catch (Exception ex)
            {
                RejoinFixDiagnostics.Warn("identity", $"Failed to delete stale rejoin artifact '{Path.GetFileName(path)}': {ex.Message}");
            }
        }

        TryDelete(RejoinFixPaths.LastHandleFile);
        TryDelete(RejoinFixPaths.LastMatchSessionFile);
        TryDelete(RejoinFixPaths.LastSquadStateFile);
        TryDelete(RejoinFixPaths.LastGameServerFile);
    }

    /// <summary>Sets the in-memory match session from an externally loaded SavedHandleInfo.</summary>
    public void SetSavedMatchSession(SavedHandleInfo? info) => _lastMatchSession = info;

    /// <summary>Manually triggers the block-match-leave mechanism for testing/debugging.</summary>
    public void ForceBlockMatchLeave()
    {
        _blockMatchLeave = true;
        Debug.WriteLine("[MANUAL] Block match leave forced via UI button");
    }

    // ── Shared JIT PUT /members/me helper ─────────────────────────────────────
    // Used by both Phase B (OnBeforeRequestAsync, on CascadeMatchmaking GET) and
    // the session discovery injection (OnBeforeResponseAsync).
    //
    // KEY FIX: sends "active":true + a connection GUID so MPSD treats the member
    // as Active.  connectionRequiredForActiveMembers=true means you MUST provide a
    // connection UUID alongside active:true (400 without it).  The connection UUID
    // is normally an RTA WebSocket ID; we generate a placeholder so MPSD accepts
    // the PUT.  MPSD validates connections via 2-3 minute heartbeats, NOT instantly,
    // and timeouts only evaluate on the next read/write — giving MCC ample time to
    // establish its real WebSocket and replace the placeholder.
    private async Task<(int code, string body)> JitPutMembersMe(
        SavedHandleInfo match,
        Dictionary<string, string> freshHeaders,
        string logMethod)
    {
        int code = 0;
        string body = "";
        try
        {
            // GET for current ETag
            using var getReq = new HttpRequestMessage(HttpMethod.Get, match.SessionUrl);
            foreach (var (k, v) in freshHeaders)
                if (k.StartsWith("x-", StringComparison.OrdinalIgnoreCase) ||
                    k.Equals("Authorization", StringComparison.OrdinalIgnoreCase))
                    getReq.Headers.TryAddWithoutValidation(k, v);
            using var getResp = await _refreshClient.SendAsync(getReq);
            string etag = getResp.Headers.ETag?.Tag ?? "";

            if (getResp.IsSuccessStatusCode && !string.IsNullOrEmpty(etag))
            {
                // PUT /members/me — active:true + connection GUID (required by
                // connectionRequiredForActiveMembers capability)
                string connGuid = GetCurrentGhostConnectionGuid();
                int restoreMemberCount = GetObservedSquadMemberCountForRestore();
                string partyProperties = restoreMemberCount > 1
                    ? ",\"custom\":{\"membercount\":" + restoreMemberCount + "}"
                    : "";
                using var putReq = new HttpRequestMessage(HttpMethod.Put, match.SessionUrl);
                putReq.Content = new StringContent(
                    "{\"members\":{\"me\":{\"properties\":{\"system\":{\"active\":true,\"connection\":\"" + connGuid + "\"}" + partyProperties + "}}}}",
                    System.Text.Encoding.UTF8, "application/json");
                putReq.Headers.TryAddWithoutValidation("If-Match", etag);
                foreach (var (k, v) in freshHeaders)
                    if (k.StartsWith("x-", StringComparison.OrdinalIgnoreCase) ||
                        k.Equals("Authorization", StringComparison.OrdinalIgnoreCase))
                        putReq.Headers.TryAddWithoutValidation(k, v);
                using var putResp = await _refreshClient.SendAsync(putReq);
                code = (int)putResp.StatusCode;
                body = await putResp.Content.ReadAsStringAsync();
            }
            else
            {
                code = (int)getResp.StatusCode;
                body = $"ETag fetch failed (status={(int)getResp.StatusCode}, etag={etag})";
            }
        }
        catch (Exception ex) { body = ex.Message; }

        OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
        {
            Method       = logMethod,
            Url          = match.SessionUrl,
            Host         = "sessiondirectory.xboxlive.com",
            Path         = new Uri(match.SessionUrl).AbsolutePath,
            RequestBody  = $"PUT /members/me with active:true + connection GUID",
            StatusCode   = code,
            ResponseBody = body.Length > 300 ? body[..300] : body,
        });

        return (code, body);
    }

    // ── Response intercept ────────────────────────────────────────────────────
    //
    // Only watched domains reach here (BeforeTunnelConnectRequest sets DecryptSsl=false
    // for everything else, so non-watched hosts are opaque TCP tunnels and never fire
    // BeforeRequest/BeforeResponse).
    //
    // Only read GET response bodies — PUT/POST/DELETE responses are small
    // acknowledgments we don't need, and buffering them adds unnecessary latency.
    //
    // Within GETs: skip changeNumber= long-polls (held open for minutes by the server).
    private async Task OnBeforeResponseAsync(object sender, SessionEventArgs e)
    {
        await OnBeforeResponseCoreAsync(sender, e);
        if (e.UserData is ProxyCaptureEntry completedEntry)
        {
            CaptureMatchActivationRoster(completedEntry, e.HttpClient.Response.StatusCode);
            CaptureBlockedLeaveMatchSnapshot(completedEntry, e.HttpClient.Response.StatusCode);

            // An error's body is the only place Xbox says why it refused. Read it
            // only when it is a small response of known length, so nothing that
            // streams is ever buffered.
            var response = e.HttpClient.Response;
            if (response.StatusCode >= 400 &&
                string.IsNullOrEmpty(completedEntry.ResponseBody) &&
                response.HasBody &&
                response.ContentLength is > 0 and <= 8192)
            {
                try
                {
                    string errorBody = await e.GetResponseBodyAsString();
                    e.SetResponseBodyString(errorBody);
                    completedEntry.ResponseBody = errorBody;
                }
                catch (Exception ex)
                {
                    RejoinFixDiagnostics.Warn("capture", $"Could not read an error response body: {ex.Message}");
                }
            }

            MatchmakingTrace.ResponseCompleted(completedEntry);
        }
    }

    private async Task OnBeforeResponseCoreAsync(object sender, SessionEventArgs e)
    {
        // Check if crash restore timeout has expired
        CheckAndClearPendingCrashRestoreTimeout();

        if (e.UserData is not ProxyCaptureEntry entry) return;

        var resp = e.HttpClient.Response;
        entry.StatusCode = resp.StatusCode;
        ConfirmMatchSessionActivation(entry, resp.StatusCode);

        var headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var h in resp.Headers)
            headers[h.Name] = h.Value;
        entry.ResponseHeaders = headers;

        // Refresh gamertag from X-Xbl-Debug header so account switches don't leave
        // us with a stale identity while the proxy remains running.
        if (headers.TryGetValue("X-Xbl-Debug", out var xblDebug) &&
            xblDebug.Contains("gamertag=", StringComparison.OrdinalIgnoreCase))
        {
            int gtIdx = xblDebug.IndexOf("gamertag=", StringComparison.OrdinalIgnoreCase) + 9;
            int gtEnd = xblDebug.IndexOf(';', gtIdx);
            string gamertag = gtEnd < 0 ? xblDebug[gtIdx..].Trim() : xblDebug[gtIdx..gtEnd].Trim();
            if (!string.Equals(_playerGamertag, gamertag, StringComparison.Ordinal))
            {
                _playerGamertag = gamertag;
                OnPlayerIdentityChanged?.Invoke(this, EventArgs.Empty);
            }
        }

        var ct = resp.ContentType ?? "";
        bool isJson = ct.Contains("json", StringComparison.OrdinalIgnoreCase)
                   || ct.Contains("text", StringComparison.OrdinalIgnoreCase)
                   || ct.Contains("xml",  StringComparison.OrdinalIgnoreCase);

        // SmartMatch ticket creation is a known finite response. Some MCC/Xbox
        // responses omit a useful Content-Type, so this must not depend on isJson.
        bool smartMatchBodyRead = false;
        if (entry.Method == "POST" &&
            entry.Host.EndsWith("smartmatch.xboxlive.com", StringComparison.OrdinalIgnoreCase) &&
            resp.HasBody)
        {
            var smartMatchBody = await e.GetResponseBodyAsString();
            entry.ResponseBody = smartMatchBody;
            e.SetResponseBodyString(smartMatchBody);
            smartMatchBodyRead = true;
            ObserveSmartMatchResponse(entry, smartMatchBody);
            if (resp.StatusCode is 200 or 201)
                RunDualQueueHook(() => DualQueue.ObserveTicketAccepted(
                    new Uri(entry.Url), entry.RequestBody, smartMatchBody));
        }

        // Temporary diagnostic: inspect the XSTS issuance response only, then
        // replace its sensitive body with a token-free summary before displaying
        // or retaining the capture entry. Restore the original bytes to MCC.
        bool xstsResponseRead = false;
        if (entry.Host.Equals("xsts.auth.xboxlive.com", StringComparison.OrdinalIgnoreCase) &&
            entry.Path.StartsWith("/xsts/authorize", StringComparison.OrdinalIgnoreCase) &&
            resp.HasBody)
        {
            string xstsBody = await e.GetResponseBodyAsString();
            string summary = ObserveXstsAuthorizationResponse(xstsBody);
            entry.ResponseBody = summary;
            RejoinFixDiagnostics.Info("xsts-probe", $"HTTP {resp.StatusCode}; {summary}");
            e.SetResponseBodyString(xstsBody);
            xstsResponseRead = true;
        }

        // ── Session discovery injection (PASSIVE MODE) ─────────────────────
        // When MCC restarts after a crash it queries GET /sessions?xuid=... .
        //
        // PASSIVE: If MPSD already returns the match session (player still active
        // on server), pass through the real response unmodified.  This lets MCC
        // see the original pre-crash member state — no fake connection GUIDs.
        //
        // FALLBACK: If MPSD returns empty (player was removed after heartbeat
        // timeout + inactiveRemovalTimeout:0), inject the match session so MCC
        // at least discovers it.  INJECT[Member] + FAKE[MatchPut] will handle
        // the rest downstream.
        //
        // MULTI-QUEUE: Check if all active queues are blocked. If so, don't accept match.
        bool injected = false;
        if (_lastMatchSession is not null &&
            entry.Method == "GET" &&
            entry.Host.EndsWith("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase) &&
            entry.Path.Contains("/sessions?", StringComparison.OrdinalIgnoreCase) &&
            resp.StatusCode == 200 &&
            resp.HasBody)
        {
            var body = await e.GetResponseBodyAsString();
            var match = _lastMatchSession;

            // Always extract XUID from the query string (needed by INJECT[Member] downstream)
            int xuidIdx = entry.Url.IndexOf("xuid=", StringComparison.OrdinalIgnoreCase);
            if (xuidIdx >= 0)
            {
                xuidIdx += 5;
                int xuidEnd = entry.Url.IndexOf('&', xuidIdx);
                string xuid = xuidEnd < 0 ? entry.Url[xuidIdx..] : entry.Url[xuidIdx..xuidEnd];
                ObservePlayerXuid(xuid);
            }

            ReadDiscoveryMatchState(
                body,
                match.SessionName,
                _playerXuid,
                out bool matchAlreadyInResults,
                out bool playerFoundForMatch);
            if (_pendingCrashRestore && matchAlreadyInResults && playerFoundForMatch)
            {
                // PASSIVE: Match session is already in MPSD discovery results AND player is in members.
                // Player is still an active member on the server — let MCC see the real response.
                // CRITICAL: Do NOT clear _pendingCrashRestore here! The flag must stay set
                // so that RequestParty and other subsequent rejoin requests can still be
                // redirected/injected. It will be cleared by ClearSavedMatchSession() or timeout.

                e.SetResponseBodyString(body);
                entry.ResponseBody = body;

                OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
                {
                    Method       = "PASS[Discovery]",
                    Url          = entry.Url,
                    Host         = entry.Host,
                    Path         = entry.Path,
                    RequestBody  = "Match session already in MPSD discovery — player confirmed as member (passive mode)",
                    StatusCode   = 200,
                    ResponseBody = body.Length > 500 ? body[..500] + "…" : body,
                });
            }
            else if (_pendingCrashRestore && matchAlreadyInResults && !playerFoundForMatch)
            {
                // CRITICAL FIX: Match in discovery but player was removed from session.
                // Need to inject player back into discovery so MCC can rejoin.
                // This fixes the case where player is removed during crash window but match is still active.
                Debug.WriteLine($"[CRASH-RESTORE] Player removed from match during crash window — injecting back into discovery");

                try
                {
                    if (TryRepairDiscoveryPlayer(body, match.SessionName, _playerXuid, out var repairedBody))
                    {
                        e.SetResponseBodyString(repairedBody);
                        entry.ResponseBody = repairedBody;
                        injected = true;

                        OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
                        {
                            Method       = "INJECT[Discovery]",
                            Url          = entry.Url,
                            Host         = entry.Host,
                            Path         = entry.Path,
                            RequestBody  = "Player removed from match during crash — re-injected into discovery results",
                            StatusCode   = 200,
                            ResponseBody = repairedBody.Length > 500 ? repairedBody[..500] + "…" : repairedBody,
                        });
                        return;
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"[CRASH-RESTORE] Failed to inject player into discovery: {ex.Message}");
                }

                // Fallback: just pass through if injection fails
                e.SetResponseBodyString(body);
                entry.ResponseBody = body;
            }
            else if (!matchAlreadyInResults && _pendingCrashRestore &&
                     (DateTime.UtcNow - match.SavedAt).TotalMinutes <= 30)
            {
                // FALLBACK: Player was removed from session (heartbeat expired).
                // Inject the match session ref so MCC can still discover it.
                // INJECT[Member] will add the player to the GET response downstream.
                string xuid = _playerXuid;
                var injectedBody =
                    "{\"results\":[{\"xuid\":\"" + xuid +
                    "\",\"startTime\":\"" + match.SavedAt.ToString("O") +
                    "\",\"sessionRef\":{\"scid\":\"" + match.Scid +
                    "\",\"templateName\":\"" + match.TemplateName +
                    "\",\"name\":\"" + match.SessionName +
                    "\"}}]}";

                bool wasCrashRestore = _pendingCrashRestore;
                // CRITICAL FIX: Do NOT clear _pendingCrashRestore here!
                // The flag must stay set throughout the rejoin window so that subsequent requests
                // (like RequestParty, member PUT, etc.) can still be properly intercepted.
                // It is cleared by ClearSavedMatchSession() on the restore timeout or an
                // account switch, or retired when a different match is confirmed.
                // _pendingCrashRestore = false;  // ← REMOVED

                e.SetResponseBodyString(injectedBody);
                entry.ResponseBody = injectedBody;
                injected = true;

                OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
                {
                    Method       = "INJECT",
                    Url          = entry.Url,
                    Host         = entry.Host,
                    Path         = entry.Path,
                    RequestBody  = wasCrashRestore
                        ? "FALLBACK injection (player removed from session) — replaced MPSD results"
                        : "Session discovery was empty — injected saved matchmaking session",
                    StatusCode   = 200,
                    ResponseBody = injectedBody,
                });
            }
            else
            {
                // Stale match session or no injection needed — pass through unmodified
                e.SetResponseBodyString(body);
                entry.ResponseBody = body;
            }
        }

        // ── Member injection into CascadeMatchmaking session GET ────────────
        // After a crash, the player is removed from the session (inactiveRemovalTimeout: 0)
        // and joinRestriction:"local" + userAuthorizationStyle prevent us from re-adding
        // via PUT /members/me (403).  Instead, when MCC GETs the match session, we modify
        // the response to include our player in the members list so MCC sees itself as a
        // member and can properly connect to the game server.
        // Retained players always receive the live body immediately. Only a
        // confirmed missing member may briefly await MCC's fresh local identity.
        bool authoritativeMatchBodyRead = false;
        LocalRestoreIdentity? fallbackIdentity = null;
        if (!injected && _lastMatchSession is not null &&
            !string.IsNullOrEmpty(_playerXuid) &&
            entry.Method == "GET" &&
            entry.Host.EndsWith("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase) &&
            entry.Path.Contains("/CascadeMatchmaking/sessions/", StringComparison.OrdinalIgnoreCase) &&
            entry.Path.Contains(_lastMatchSession.SessionName, StringComparison.OrdinalIgnoreCase) &&
            resp.StatusCode == 200 &&
            resp.HasBody)
        {
            _localRestoreRequests.TryGetValue(entry, out var restoreRequestStamp);
            string body = await e.GetResponseBodyAsString();
            // Match GETs remain passive during restore.  The known-working
            // implementation lets MCC consume the real service body while the
            // replacement identity is synchronized in the background; a failed
            // background PUT must not hold or replace this read.
            PersistMatchmakingSessionDocument(entry.Url, body);
            e.SetResponseBodyString(body);
            entry.ResponseBody = body;

            // A real MPSD response is authoritative when it contains the
            // restarted player.  If MPSD has actually removed that member,
            // leave the body available to the narrowly-scoped fallback member
            // recovery below; discovery/member recovery is documented for this
            // case only.
            authoritativeMatchBodyRead =
                !_pendingCrashRestore || MatchRosterContainsPlayer(body, _playerXuid);

            if (_pendingCrashRestore && !authoritativeMatchBodyRead)
            {
                RejoinFixDiagnostics.Warn(
                    "restore",
                    $"Live MPSD roster for {_lastMatchSession.SessionShort} no longer contains xuid={_playerXuid}; entering documented fallback member recovery.");

                if (restoreRequestStamp is not null)
                    fallbackIdentity = await WaitForLocalRestoreIdentityAsync(entry.Url, body, restoreRequestStamp.Generation);
            }
        }

        bool memberInjected = false;
        if (EnableSyntheticMatchRecovery && _pendingCrashRestore &&
            !authoritativeMatchBodyRead && !injected && _lastMatchSession is not null &&
            fallbackIdentity is not null &&
            !string.IsNullOrEmpty(_playerXuid) &&
            entry.Method == "GET" &&
            entry.Host.EndsWith("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase) &&
            entry.Path.Contains("/CascadeMatchmaking/sessions/", StringComparison.OrdinalIgnoreCase) &&
            entry.Path.Contains(_lastMatchSession.SessionName, StringComparison.OrdinalIgnoreCase) &&
            resp.StatusCode == 200 &&
            resp.HasBody)
        {
            var body = await e.GetResponseBodyAsString();
            // Do not gate this response on background MPSD synchronization.  If
            // the service has removed the player, the narrowly-scoped member
            // fallback below handles that response instead.
            PersistMatchmakingSessionDocument(entry.Url, body);
            // Only recover when the real service body truly lacks our roster
            // member.  Do not use a substring test: the XUID must be the
            // member's authoritative constants.system.xuid.
            lock (_matchActivationLock)
            {
                if (IsCurrentLocalRestoreIdentity(fallbackIdentity, entry.Url) &&
                    !MatchRosterContainsPlayer(body, fallbackIdentity.PlayerXuid))
                {
                    try
                    {
                        string connGuid = fallbackIdentity.ConnectionGuid;
                        string subscriptionId = fallbackIdentity.SubscriptionId;
                        IReadOnlyList<string> changeTypes = fallbackIdentity.ChangeTypes;
                        int restoreMemberCount = fallbackIdentity.MemberCount;
                        if (TryReconstructMatchMember(
                            body, fallbackIdentity.PlayerXuid, connGuid, subscriptionId, changeTypes,
                            restoreMemberCount, fallbackIdentity.Gamertag, fallbackIdentity.SavedAt,
                            out var modified, out var memberJson, out var nextIdx))
                        {
                            e.SetResponseBodyString(modified);
                            entry.ResponseBody = modified;
                            memberInjected = true;

                            // Cache the injected body + ETag for faking subsequent PUT responses.
                            // When MCC PUTs to this session, MPSD returns 403 (not a real member).
                            // We intercept that 403 and return this cached body as a fake 200.
                            _cachedInjectedMatchBody = modified;
                            string respEtag = "";
                            if (entry.ResponseHeaders.TryGetValue("ETag", out var et))
                                respEtag = et;
                            _cachedInjectedMatchEtag = respEtag;

                            RejoinFixDiagnostics.Info(
                                "restore",
                                $"Injected missing match member using live rejoin identity xuid={_playerXuid} guid={connGuid} subscription={ShortIdentityValue(subscriptionId)} membercount={FormatRestoreMemberCount(restoreMemberCount)} into {_lastMatchSession.SessionShort}.");

                            OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
                            {
                                Method       = "INJECT[Member]",
                                Url          = entry.Url,
                                Host         = entry.Host,
                                Path         = entry.Path,
                                RequestBody  = $"Added xuid={_playerXuid} as member {nextIdx} (conn={connGuid[..8]}…) gt={_playerGamertag}",
                                StatusCode   = 200,
                                ResponseBody = memberJson.Length > 400 ? memberJson[..400] : memberJson,
                            });
                        }
                    }
                    catch (Exception ex)
                    {
                        OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
                        {
                            Method = "INJECT[Member]", Url = entry.Url, Host = "diag",
                            Path = "", StatusCode = 0, ResponseBody = "Parse error: " + ex.Message,
                        });
                        // Fall through — don't modify the response on error
                    }
                }
            }

            if (!memberInjected)
            {
                // Player already in members or injection failed — pass through
                e.SetResponseBodyString(body);
                entry.ResponseBody = body;
            }
            injected = memberInjected; // prevent double-read in normal capture
        }

        // ── Fake PUT response for CascadeMatchmaking during crash restore ──
        // When MCC finds itself in the injected member list, it tries to PUT
        // to the match session to update its member state. MPSD returns 403
        // (joinRestriction:"local" + not a real member). We intercept this
        // and return the cached INJECT[Member] body as a fake 200 so MCC
        // believes the PUT succeeded and proceeds to connect to the game server.
        if (EnableSyntheticMatchRecovery && _pendingCrashRestore &&
            !injected && !memberInjected && !authoritativeMatchBodyRead &&
            _cachedInjectedMatchBody is not null &&
            _lastMatchSession is not null &&
            entry.Method == "PUT" &&
            entry.Host.EndsWith("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase) &&
            entry.Path.Contains("/CascadeMatchmaking/sessions/", StringComparison.OrdinalIgnoreCase) &&
            entry.Path.Contains(_lastMatchSession.SessionName, StringComparison.OrdinalIgnoreCase) &&
            (resp.StatusCode == 403 || resp.StatusCode == 404 || resp.StatusCode == 409))
        {
            int originalStatus = resp.StatusCode;

            // Replace the error with the cached session body
            e.SetResponseBodyString(_cachedInjectedMatchBody);
            resp.StatusCode = 200;
            entry.StatusCode = 200;
            entry.ResponseBody = "[FAKE 200] Returned cached INJECT[Member] body (" + _cachedInjectedMatchBody.Length + " bytes)";

            // Set proper response headers so MCC treats this as a real session document
            if (!string.IsNullOrEmpty(_cachedInjectedMatchEtag))
            {
                resp.Headers.RemoveHeader("ETag");
                resp.Headers.AddHeader("ETag", _cachedInjectedMatchEtag);
            }
            resp.Headers.RemoveHeader("Content-Type");
            resp.Headers.AddHeader("Content-Type", "application/json");

            injected = true;
            RejoinFixDiagnostics.Info(
                "restore",
                $"Faked match-member PUT {originalStatus}->200 for {_lastMatchSession.SessionShort} using the reconstructed authoritative session body.");
            OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
            {
                Method       = "FAKE[MatchPut]",
                Url          = entry.Url,
                Host         = entry.Host,
                Path         = entry.Path,
                RequestBody  = $"Intercepted {originalStatus}→200 on PUT to CascadeMatchmaking",
                StatusCode   = 200,
                ResponseBody = $"Returned cached body ({_cachedInjectedMatchBody.Length} bytes) etag={_cachedInjectedMatchEtag}",
            });
        }

        // ── Game Server Observation (PlayFab response interception) ─────────────
        // Learn the active dedicated server from PlayFab responses. RequestParty is
        // the normal path, but MCC builds have used nearby PlayFab endpoints too, so
        // key off the server fields rather than only one URL shape.
        bool isRequestPartyResponse =
            entry.Host.Contains("playfabapi.com", StringComparison.OrdinalIgnoreCase) &&
            entry.Path.Contains("/Party/RequestParty", StringComparison.OrdinalIgnoreCase);
        if (!injected && !memberInjected &&
            entry.Host.Contains("playfabapi.com", StringComparison.OrdinalIgnoreCase) &&
            (!_pendingCrashRestore || isRequestPartyResponse) &&
            resp.StatusCode == 200 &&
            resp.HasBody)
        {
            var body = await e.GetResponseBodyAsString();

            try
            {
                if (TryParsePlayFabGameServer(body, out var serverInfo))
                {
                    if (!_pendingCrashRestore && !string.IsNullOrWhiteSpace(serverInfo.IPv4Address))
                    {
                        bool changedServer = !string.Equals(
                            _currentObservedGameServerInfo?.IPv4Address,
                            serverInfo.IPv4Address,
                            StringComparison.OrdinalIgnoreCase);

                        SetCurrentGameServer(serverInfo);
                        _gameServerRedirectionActive = false;  // Not active yet; only activate on crash restore

                        entry.ResponseBody = $"{(changedServer ? "UPDATED" : "REFRESHED")} game server: {serverInfo.ServerShort}";

                        OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
                        {
                            Method = "CACHE[GameServer]",
                            Url = entry.Url,
                            Host = entry.Host,
                            Path = entry.Path,
                            RequestBody = "Current game server info observed from latest PlayFab response",
                            StatusCode = 200,
                            ResponseBody = $"Region: {serverInfo.Region} | Server: {serverInfo.IPv4Address}:{serverInfo.Ports.FirstOrDefault()?.Num ?? 0} | ServerId: {ShortServerId(serverInfo.ServerId)}",
                        });
                        return;  // Skip normal body capture, we already have the data
                    }
                    // On restart: if we have cached server info, redirect to it
                    else if (_pendingCrashRestore && !string.IsNullOrWhiteSpace(serverInfo.IPv4Address))
                    {
                        bool changedServer = !string.Equals(
                            _currentObservedGameServerInfo?.IPv4Address,
                            serverInfo.IPv4Address,
                            StringComparison.OrdinalIgnoreCase);

                        SetCurrentGameServer(serverInfo);
                        _gameServerRedirectionActive = false;
                        RejoinFixDiagnostics.Info(
                            "game-server",
                            $"Accepted live PlayFab assignment party={serverInfo.PartyId} server={serverInfo.ServerId} vm={serverInfo.VmId} ip={serverInfo.IPv4Address} fqdn={serverInfo.FQDN} region={serverInfo.Region} state={serverInfo.State} build={serverInfo.BuildId} dtls={serverInfo.DTLSCertificateSHA2Thumbprint} ports={string.Join(',', serverInfo.Ports.Select(port => $"{port.Name}:{port.Num}/{port.Protocol}"))}.");
                        entry.ResponseBody = body;
                        e.SetResponseBodyString(body);

                        OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
                        {
                            Method = "LIVE[GameServer]",
                            Url = entry.Url,
                            Host = entry.Host,
                            Path = entry.Path,
                            RequestBody = "Crash restore active; accepted current PlayFab server assignment",
                            StatusCode = 200,
                            ResponseBody = $"{(changedServer ? "UPDATED" : "REFRESHED")} live server: {serverInfo.ServerShort}",
                        });

                        // RequestParty is the final documented live authority,
                        // but receiving the assignment is not proof that MCC has
                        // connected to it. Keep the restore window, local match
                        // PUT handling, and leave protection active until the
                        // normal explicit clear or restore timeout.
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                // Log error but don't break the response
                OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
                {
                    Method = "ERROR[GameServer]",
                    Url = entry.Url,
                    Host = entry.Host,
                    Path = entry.Path,
                    RequestBody = "Failed to parse PlayFab game server response",
                    StatusCode = 500,
                    ResponseBody = ex.Message,
                });
            }

            // Still capture the body for normal logging
            entry.ResponseBody = body;
            e.SetResponseBodyString(body);
        }

        // ── Normal body capture ────────────────────────────────────────────
        if (entry.Method == "GET" &&
            entry.Host.EndsWith("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase) &&
            entry.Path.Contains("/CascadeSquadSession/sessions/", StringComparison.OrdinalIgnoreCase) &&
            resp.StatusCode == 200 &&
            resp.HasBody &&
            ShouldReadBody(entry.Url))
        {
            var squadBody = await e.GetResponseBodyAsString();
            ObserveNetworkRegionLatencies(squadBody, "squad-response");
            ObserveSquadSessionDocument(entry.Url, squadBody, "response-get");
            RunDualQueueHook(DualQueue.ObserveSquadRead);
            RunDualQueueHook(() => DualQueue.ObserveSquad(new Uri(entry.Url), squadBody));
            e.SetResponseBodyString(squadBody);
            if (string.IsNullOrEmpty(entry.ResponseBody))
                entry.ResponseBody = squadBody;
        }

        if (!smartMatchBodyRead && !xstsResponseRead && !injected && !memberInjected && !authoritativeMatchBodyRead && isJson && resp.HasBody && (entry.Method == "GET" || entry.Method == "POST") && ShouldReadBody(entry.Url))
        {
            var body = await e.GetResponseBodyAsString();
            if (resp.StatusCode == 200)
                RunDualQueueHook(() => body = DualQueue.RewriteSessionResponse(new Uri(entry.Url), body));
            ObserveNetworkRegionLatencies(body, entry.Url);
            PersistMatchmakingSessionDocument(entry.Url, body);
            entry.ResponseBody = body;
            // Must re-set or the connection will fail (body stream is consumed)
            e.SetResponseBodyString(body);
        }

        OnRequestCaptured?.Invoke(this, entry);
    }

    private void PersistMatchmakingSessionDocument(string url, string body)
    {
        if (string.IsNullOrWhiteSpace(body) ||
            !url.Contains("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase))
            return;

        RunDualQueueHook(() => DualQueue.ObserveMatchDocument(new Uri(url), body));

        string? path = null;
        string label = "";
        if (url.Contains("/CascadeMatchTicketSession/sessions/", StringComparison.OrdinalIgnoreCase))
        {
            path = RejoinFixPaths.LastMatchTicketSessionDocumentFile;
            label = "match ticket session";
        }
        else if (url.Contains("/CascadeMatchmaking/sessions/", StringComparison.OrdinalIgnoreCase))
        {
            path = RejoinFixPaths.LastMatchmakingSessionDocumentFile;
            label = "matchmaking session";
        }

        if (path is null)
            return;

        try
        {
            // Validate before replacing the last known-good capture, then preserve
            // the exact service document rather than reshaping it.
            using var document = JsonDocument.Parse(body);
            RejoinFixPaths.EnsureRootDirectory();
            File.WriteAllText(path, body);
            RejoinFixDiagnostics.Info("capture", $"Saved latest {label} document for passive analysis.");
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("capture", $"Failed to persist {label} document: {ex.Message}");
        }
    }

    /// <summary>
    /// Returns true only for URL patterns where we know the response is a finite,
    /// well-formed JSON document worth capturing.  Everything else is let through
    /// without body interception to avoid blocking game-critical connections.
    /// </summary>
    private static bool ShouldReadBody(string url)
    {

        // Never read bodies for services known to use streaming, long-polling,
        // or certificate-pinned connections — these would block the game thread.
        foreach (var b in _bypassHosts)
            if (url.Contains(b, StringComparison.OrdinalIgnoreCase))
                return false;

        // Halo Waypoint API — service records, lobby data (always finite JSON)
        if (url.Contains("halowaypoint.com", StringComparison.OrdinalIgnoreCase))
            return true;

        // PlayFab — matchmaking / telemetry (finite JSON)
        if (url.Contains("playfabapi.com", StringComparison.OrdinalIgnoreCase))
            return true;

        if (url.Contains("smartmatch.xboxlive.com", StringComparison.OrdinalIgnoreCase))
            return true;

        // Xbox Live activity/rejoin handles — POST response contains the new handle ID;
        // GET response contains the handle document with sessionRef.
        if (url.Contains("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase) &&
            url.Contains("/handles", StringComparison.OrdinalIgnoreCase))
            return true;

        // Xbox Live session DOCUMENT (specific session by ID).
        // Xbox Live long-polls add ?changeNumber=N to hold the connection open for
        // minutes waiting for state changes — reading those blocks the game thread.
        // All OTHER query params (include=, version=, …) return finite JSON immediately.
        if (url.Contains("/serviceconfigs/", StringComparison.OrdinalIgnoreCase) &&
            url.Contains("/sessions/",       StringComparison.OrdinalIgnoreCase))
        {
            // changeNumber = long-poll subscription → skip.  Everything else is fine.
            return !url.Contains("changeNumber=", StringComparison.OrdinalIgnoreCase);
        }

        return false;
    }

    // ── Domain filter ─────────────────────────────────────────────────────────
    private static bool IsDomainWatched(string host)
    {
        foreach (var d in _watchedDomains)
            if (host.EndsWith(d, StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    private string ObserveXstsAuthorizationResponse(string body)
    {
        bool tokenPresent = false;
        string? tokenFingerprint = null;
        DateTimeOffset? notAfterUtc = null;
        try
        {
            using var doc = JsonDocument.Parse(body);
            JsonElement root = doc.RootElement;
            tokenPresent = root.TryGetProperty("Token", out JsonElement token) &&
                           token.ValueKind == JsonValueKind.String &&
                           !string.IsNullOrWhiteSpace(token.GetString());
            if (tokenPresent && TryGetXstsTokenFingerprint(token.GetString()!, out string parsedFingerprint))
                tokenFingerprint = parsedFingerprint;
            if (root.TryGetProperty("NotAfter", out JsonElement expiry) &&
                expiry.ValueKind == JsonValueKind.String &&
                DateTimeOffset.TryParse(
                    expiry.GetString(),
                    CultureInfo.InvariantCulture,
                    DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal,
                    out DateTimeOffset parsedNotAfter))
            {
                notAfterUtc = parsedNotAfter.ToUniversalTime();
            }
        }
        catch
        {
            return "XSTS response observed but was not parseable JSON; response content redacted.";
        }

        bool authorizationMatched = false;
        if (tokenFingerprint is not null && notAfterUtc is not null)
        {
            lock (_smartMatchAuthLock)
            {
                _xstsNotAfterByTokenFingerprint[tokenFingerprint] = notAfterUtc.Value;
                if (_smartMatchRequestHeaders.TryGetValue("Authorization", out string? authorization) &&
                    TryGetXstsTokenFingerprint(authorization, out string currentFingerprint) &&
                    string.Equals(currentFingerprint, tokenFingerprint, StringComparison.Ordinal))
                {
                    _smartMatchNotAfterUtc = notAfterUtc;
                    if (!string.IsNullOrWhiteSpace(_smartMatchServiceConfigId))
                    {
                        PersistSmartMatchAuthorization(
                            authorization,
                            _smartMatchRequestHeaders,
                            _smartMatchServiceConfigId,
                            _smartMatchAuthCapturedAtUtc,
                            _smartMatchAuthSourceHost,
                            notAfterUtc);
                        authorizationMatched = true;
                    }
                }
            }
        }

        if (authorizationMatched)
            RejoinFixDiagnostics.Info("xsts-probe", "Matched XSTS NotAfter to the captured population authorization.");

        return $"XSTS issuance response observed; token_present={tokenPresent}; NotAfter={(notAfterUtc is null ? "missing or invalid" : notAfterUtc.Value.ToString("O", CultureInfo.InvariantCulture))}; authorization_match={(authorizationMatched ? "yes" : "pending")}";
    }

    private static bool TryGetXstsTokenFingerprint(string tokenOrAuthorization, out string fingerprint)
    {
        fingerprint = "";
        string token = tokenOrAuthorization;
        if (token.StartsWith("XBL3.0 ", StringComparison.OrdinalIgnoreCase))
        {
            int separator = token.IndexOf(';');
            if (separator < 0 || separator == token.Length - 1)
                return false;
            token = token[(separator + 1)..].Trim();
        }

        if (string.IsNullOrWhiteSpace(token))
            return false;
        fingerprint = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(token)));
        return true;
    }

    private void ObserveSmartMatchResponse(ProxyCaptureEntry entry, string body)
    {
        try
        {
            using var doc = JsonDocument.Parse(body);
            if (!doc.RootElement.TryGetProperty("waitTime", out var waitElement) ||
                !waitElement.TryGetInt32(out int waitSeconds) || waitSeconds < 0)
                return;

            string ticketId = doc.RootElement.TryGetProperty("ticketId", out var ticketElement)
                ? ticketElement.GetString() ?? ""
                : "";
            int giveUpSeconds = 120;
            try
            {
                using var requestDoc = JsonDocument.Parse(entry.RequestBody);
                if (requestDoc.RootElement.TryGetProperty("giveUpDuration", out var giveUpElement) &&
                    giveUpElement.TryGetInt32(out int parsedGiveUp) && parsedGiveUp > 0)
                    giveUpSeconds = parsedGiveUp;
            }
            catch { }

            string hopperName = "";
            var pathSegments = entry.Path.Split('/', StringSplitOptions.RemoveEmptyEntries);
            int hopperIndex = Array.FindIndex(pathSegments, x => x.Equals("hoppers", StringComparison.OrdinalIgnoreCase));
            if (hopperIndex >= 0 && hopperIndex + 1 < pathSegments.Length)
                hopperName = Uri.UnescapeDataString(pathSegments[hopperIndex + 1]);

            bool ranked = hopperName.Contains("Ranked", StringComparison.OrdinalIgnoreCase);
            var estimate = new SmartMatchWaitEstimate(ticketId, hopperName, waitSeconds, giveUpSeconds, DateTimeOffset.UtcNow,
                ranked ? RankedSearch.ReadRank(entry.RequestBody) : null);
            OnSmartMatchWaitEstimateChanged?.Invoke(this, estimate);

            RejoinFixPaths.EnsureRootDirectory();
            File.WriteAllText(RejoinFixPaths.LastSmartMatchTicketFile, JsonSerializer.Serialize(new
            {
                capturedAt = estimate.CapturedAtUtc,
                stage = "response",
                entry.Method,
                entry.Url,
                entry.Host,
                entry.Path,
                entry.StatusCode,
                entry.RequestBody,
                responseBody = body
            }, new JsonSerializerOptions { WriteIndented = true }));
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("smartmatch", $"Failed to parse wait estimate: {ex.Message}");
        }
    }

    private HttpRequestMessage CreateSmartMatchRequest(HttpMethod method, Uri uri, string? body = null)
    {
        Dictionary<string, string> headers;
        lock (_smartMatchAuthLock)
            headers = new Dictionary<string, string>(_smartMatchRequestHeaders, StringComparer.OrdinalIgnoreCase);
        var request = new HttpRequestMessage(method, uri);
        foreach (var (name, value) in headers)
            request.Headers.TryAddWithoutValidation(name, value);
        request.Headers.Remove("X-Xbl-Contract-Version");
        request.Headers.TryAddWithoutValidation("X-Xbl-Contract-Version", "103");
        if (body is not null)
            request.Content = new StringContent(body, Encoding.UTF8, "application/json");
        return request;
    }

    private string? _rejectedPopulationAuthorization;

    public bool HasPopulationAuthorization
    {
        get
        {
            lock (_smartMatchAuthLock)
                return !string.IsNullOrWhiteSpace(_smartMatchServiceConfigId) && _smartMatchRequestHeaders.ContainsKey("Authorization");
        }
    }

    public async Task<(long kills, long deaths)?> GetCareerTotalsAsync(string xuid)
    {
        string? authorization;
        lock (_smartMatchAuthLock)
            _smartMatchRequestHeaders.TryGetValue("Authorization", out authorization);
        if (string.IsNullOrWhiteSpace(authorization) || string.IsNullOrWhiteSpace(xuid)) return null;
        try
        {
            using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
            using var request = new HttpRequestMessage(HttpMethod.Post, "https://userstats.xboxlive.com/batch");
            request.Headers.TryAddWithoutValidation("Authorization", authorization);
            request.Headers.TryAddWithoutValidation("X-Xbl-Contract-Version", "1");
            request.Content = new StringContent(XboxCareerStats.CreateRequest(xuid), Encoding.UTF8, "application/json");
            using var response = await _refreshClient.SendAsync(request, timeout.Token);
            if (!response.IsSuccessStatusCode) return null;
            return XboxCareerStats.Parse(await response.Content.ReadAsStringAsync(timeout.Token), xuid);
        }
        catch (Exception) { return null; }
    }

    /// <summary>The signed-in account's own Xbox block list with gamertags, read with the sign-in captured from MCC.</summary>
    public Task<IReadOnlyList<BlockedPlayer>> GetBlockListAsync(CancellationToken cancellationToken = default) =>
        WithXboxSignInAsync(authorization => XboxBlockList.FetchAsync(_refreshClient, authorization, cancellationToken));

    /// <summary>Puts one player on the signed-in account's Xbox block list, or takes them off.</summary>
    public Task SetBlockedAsync(string xuid, bool blocked, CancellationToken cancellationToken = default) =>
        WithXboxSignInAsync(async authorization =>
        {
            await XboxBlockList.SetBlockedAsync(_refreshClient, authorization, xuid, blocked, cancellationToken);
            return true;
        });

    private async Task<T> WithXboxSignInAsync<T>(Func<string, Task<T>> call)
    {
        const string howToSignIn = "Start the MCC Data Proxy on Dashboard, launch MCC, and start a matchmaking search.";
        string? authorization;
        lock (_smartMatchAuthLock)
            _smartMatchRequestHeaders.TryGetValue("Authorization", out authorization);
        if (string.IsNullOrWhiteSpace(authorization))
            throw new InvalidOperationException($"Xbox sign-in is missing. {howToSignIn}");
        try
        {
            return await call(authorization);
        }
        catch (XboxSignInRejectedException)
        {
            ClearPersistedSmartMatchAuthorization(authorization);
            throw new InvalidOperationException($"Xbox rejected the saved sign-in, so it was cleared. {howToSignIn}");
        }
    }

    public async Task<HopperPopulationResult> GetHopperStatisticsAsync(string hopperName, CancellationToken cancellationToken = default)
    {
        Dictionary<string, string> headers;
        string scid;
        lock (_smartMatchAuthLock)
        {
            headers = new Dictionary<string, string>(_smartMatchRequestHeaders, StringComparer.OrdinalIgnoreCase);
            scid = _smartMatchServiceConfigId;
        }

        if (string.IsNullOrWhiteSpace(scid) || headers.Count == 0)
            return new HopperPopulationResult(hopperName, null, null, "Waiting for MCC authorization. Start the MCC Data Proxy, launch MCC, start matchmaking, then cancel and return to the lobby; collection resumes when a fresh token is captured.");

        string url = $"https://smartmatch.xboxlive.com/serviceconfigs/{Uri.EscapeDataString(scid)}/hoppers/{Uri.EscapeDataString(hopperName)}/stats";
        try
        {
            using var request = new HttpRequestMessage(HttpMethod.Get, url);
            foreach (var (name, value) in headers)
            {
                if (name.Equals("Host", StringComparison.OrdinalIgnoreCase) ||
                    name.Equals("Content-Length", StringComparison.OrdinalIgnoreCase) ||
                    name.Equals("Content-Type", StringComparison.OrdinalIgnoreCase) ||
                    name.Equals("Signature", StringComparison.OrdinalIgnoreCase) ||
                    name.Equals("If-Match", StringComparison.OrdinalIgnoreCase))
                    continue;
                request.Headers.TryAddWithoutValidation(name, value);
            }
            request.Headers.Remove("X-Xbl-Contract-Version");
            request.Headers.TryAddWithoutValidation("X-Xbl-Contract-Version", "103");

            using var response = await _refreshClient.SendAsync(request, cancellationToken);
            string body = await response.Content.ReadAsStringAsync(cancellationToken);
            if (!response.IsSuccessStatusCode)
            {
                if (response.StatusCode == HttpStatusCode.Unauthorized)
                {
                    headers.TryGetValue("Authorization", out string? attemptedAuthorization);
                    ClearPersistedSmartMatchAuthorization(attemptedAuthorization);
                }

                string detail = body.Length > 180 ? body[..180] + "…" : body;
                return new HopperPopulationResult(
                    hopperName,
                    null,
                    null,
                    string.IsNullOrWhiteSpace(detail)
                        ? $"HTTP {(int)response.StatusCode}"
                        : $"HTTP {(int)response.StatusCode}: {detail}");
            }

            using var doc = JsonDocument.Parse(body);
            int? waitTime = doc.RootElement.TryGetProperty("waitTime", out var wait) && wait.TryGetInt32(out int parsedWait)
                ? parsedWait : null;
            int? population = doc.RootElement.TryGetProperty("population", out var pop) && pop.TryGetInt32(out int parsedPopulation)
                ? parsedPopulation : null;
            return new HopperPopulationResult(hopperName, waitTime, population, "");
        }
        catch (Exception ex)
        {
            return new HopperPopulationResult(hopperName, null, null, ex.Message);
        }
    }

    private static bool ShouldDecryptTunnel(string host, int processId)
    {
        if (!IsDomainWatched(host))
            return false;

        if (IsKnownXboxShellProcess(processId))
        {
            RejoinFixDiagnostics.Info("proxy", $"Bypassed TLS interception for Xbox shell process on {host}.");
            return false;
        }

        return true;
    }

    private static bool IsKnownXboxShellProcess(int processId)
    {
        if (processId <= 0)
            return false;

        try
        {
            using var process = Process.GetProcessById(processId);
            string processName = process.ProcessName;
            foreach (var name in _xboxShellProcessNames)
            {
                if (processName.Equals(name, StringComparison.OrdinalIgnoreCase))
                    return true;
            }
        }
        catch
        {
            // If process lookup fails, keep the old host-based behavior so rejoin capture still works.
        }

        return false;
    }

    // ── WinINet (no admin) ────────────────────────────────────────────────────
    private void SetWinINetProxy(string proxyAddress)
    {
        ToolboxWinInetProxy.Enable(
            proxyAddress,
            string.Join(';', _systemProxyBypassHosts),
            StartProxyWatchdog);
    }

    private static void RestoreWinINetProxy() => ToolboxWinInetProxy.RestoreForCurrentProcess();

    // ── WinHTTP (administrator; needed for Microsoft Store MCC) ──────────────
    private void TrySetWinHttpProxy()
    {
        string proxyAddress = $"127.0.0.1:{Port}";
        string proxyBypass = string.Join(';', _systemProxyBypassHosts);
        if (!ToolboxWinHttpProxy.Enable(proxyAddress, proxyBypass, Environment.ProcessId))
            NotifyWinHttpManualFallback("Windows rejected the WinHTTP proxy update or its recovery lease.");
    }

    internal static bool TryRestoreWinHttpProxy() => ToolboxWinHttpProxy.RecoverStaleProxy();

    private void NotifyWinHttpManualFallback(string reason)
    {
        RejoinFixDiagnostics.Warn("proxy", $"WinHTTP proxy update was skipped: {reason}");
        WinHttpManualSetRequired?.Invoke(this, "netsh winhttp import proxy source=ie");
    }

    private static void StartProxyWatchdog()
    {
        string executablePath = Environment.ProcessPath
            ?? throw new InvalidOperationException("Could not locate the Toolbox executable for proxy recovery.");
        var startInfo = new ProcessStartInfo
        {
            FileName = executablePath,
            UseShellExecute = false,
            CreateNoWindow = true,
            WindowStyle = ProcessWindowStyle.Hidden
        };

        if (Path.GetFileNameWithoutExtension(executablePath).Equals("dotnet", StringComparison.OrdinalIgnoreCase))
        {
            string assemblyPath = Assembly.GetEntryAssembly()?.Location
                ?? throw new InvalidOperationException("Could not locate the Toolbox assembly for proxy recovery.");
            startInfo.ArgumentList.Add(assemblyPath);
        }

        startInfo.ArgumentList.Add("--proxy-watchdog");
        startInfo.ArgumentList.Add(Environment.ProcessId.ToString());

        using var watchdog = Process.Start(startInfo)
            ?? throw new InvalidOperationException("Could not start the Toolbox proxy recovery watchdog.");
    }

    internal static bool TryGetProxyWatchdogOwnerPid(IReadOnlyList<string> arguments, out int ownerProcessId)
    {
        ownerProcessId = 0;
        return arguments.Count == 2 &&
               arguments[0].Equals("--proxy-watchdog", StringComparison.OrdinalIgnoreCase) &&
               int.TryParse(arguments[1], out ownerProcessId) &&
               ownerProcessId > 0;
    }

    internal static async Task RunProxyWatchdogAsync(int ownerProcessId)
    {
        Process? owner = null;
        try
        {
            try { owner = Process.GetProcessById(ownerProcessId); }
            catch { }

            while (HasProxyLease(ownerProcessId))
            {
                if (owner is null)
                    break;

                try
                {
                    if (owner.HasExited)
                        break;
                }
                catch
                {
                    break;
                }

                await Task.Delay(500).ConfigureAwait(false);
            }

            if (HasProxyLease(ownerProcessId))
            {
                ToolboxWinInetProxy.RestoreForOwner(ownerProcessId);
                ToolboxWinHttpProxy.RestoreForOwner(ownerProcessId);
            }
        }
        finally
        {
            owner?.Dispose();
        }
    }

    private static bool HasProxyLease(int ownerProcessId) =>
        ToolboxWinInetProxy.LeaseBelongsTo(ownerProcessId) ||
        ToolboxWinHttpProxy.LeaseBelongsTo(ownerProcessId);

    private string GetCurrentGhostConnectionGuid()
    {
        if (_ghostSession is not null && !string.IsNullOrWhiteSpace(_ghostSession.ConnectionGuid))
            return _ghostSession.ConnectionGuid;

        if (_lastMatchSession is not null && !string.IsNullOrWhiteSpace(_lastMatchSession.ConnectionGuid))
            return _lastMatchSession.ConnectionGuid;

        return PlaceholderConnectionGuid;
    }

    private int GetObservedSquadMemberCountForRestore()
    {
        // The first post-restart squad write owns the complete live identity
        // generation, including party size. Never combine its GUID/subscription
        // with a pre-crash member count.
        if (_pendingCrashRestore)
            return _restoreIdentityLatched ? _restoreObservedSquadMemberCount : 0;

        if (_ghostSession?.ObservedSquadMemberCount > 0)
            return _ghostSession.ObservedSquadMemberCount;

        if (_lastMatchSession?.ObservedSquadMemberCount > 0)
            return _lastMatchSession.ObservedSquadMemberCount;

        if (_lastSquadState?.MemberCount > 0)
            return _lastSquadState.MemberCount;

        // Unknown is not solo. A party restore without a proven count must stop
        // instead of silently publishing membercount=1.
        return 0;
    }

    private void CaptureBlockedLeaveMatchSnapshot(ProxyCaptureEntry entry, int statusCode)
    {
        // Capture exactly what this restore's client GET received. Never load a
        // document from disk or borrow one from another account/restart.
        if (entry.Method != "GET" || statusCode != 200 ||
            !_localRestoreRequests.TryGetValue(entry, out var stamp) ||
            string.IsNullOrWhiteSpace(entry.ResponseBody))
            return;

        try
        {
            using var document = JsonDocument.Parse(entry.ResponseBody);
            var root = document.RootElement;
            if (root.ValueKind != JsonValueKind.Object ||
                !root.TryGetProperty("constants", out var constants) || constants.ValueKind != JsonValueKind.Object ||
                !root.TryGetProperty("properties", out var properties) || properties.ValueKind != JsonValueKind.Object ||
                !root.TryGetProperty("members", out var members) || members.ValueKind != JsonValueKind.Object)
                return;

            lock (_matchActivationLock)
            {
                if (_stopRequested || !_pendingCrashRestore || _ghostSession is null ||
                    stamp.Generation != _localRestoreIdentityGeneration ||
                    !IsExactRestoreMatchUrl(entry.Url, _ghostSession.Scid, _ghostSession.TemplateName, _ghostSession.SessionName) ||
                    !MatchRosterContainsPlayer(entry.ResponseBody, _playerXuid))
                    return;

                entry.ResponseHeaders.TryGetValue("ETag", out var etag);
                _blockedLeaveMatchSnapshot = new BlockedLeaveMatchSnapshot(
                    stamp.Generation, entry.Url, _playerXuid, entry.ResponseBody, etag ?? "");
            }
        }
        catch (JsonException)
        {
            // Malformed service responses cannot become local session replies.
        }
    }

    private string RespondToBlockedMatchLeave(SessionEventArgs session, ProxyCaptureEntry entry)
    {
        lock (_matchActivationLock)
        {
            var snapshot = _blockedLeaveMatchSnapshot;
            bool hasCurrentSnapshot = !_stopRequested && _pendingCrashRestore && _ghostSession is not null &&
                snapshot is not null && snapshot.Generation == _localRestoreIdentityGeneration &&
                string.Equals(snapshot.PlayerXuid, _playerXuid, StringComparison.Ordinal) &&
                IsExactRestoreMatchUrl(snapshot.Url, _ghostSession.Scid, _ghostSession.TemplateName, _ghostSession.SessionName) &&
                IsExactRestoreMatchUrl(entry.Url, _ghostSession.Scid, _ghostSession.TemplateName, _ghostSession.SessionName);

            string body = hasCurrentSnapshot ? snapshot!.Body : "{}";
            session.Ok(body);
            if (hasCurrentSnapshot)
            {
                var headers = session.HttpClient.Response.Headers;
                headers.RemoveHeader("Content-Type");
                headers.AddHeader("Content-Type", "application/json");
                headers.RemoveHeader("ETag");
                if (!string.IsNullOrEmpty(snapshot!.ETag))
                    headers.AddHeader("ETag", snapshot.ETag);
                entry.ResponseHeaders = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    ["Content-Type"] = "application/json",
                    ["ETag"] = snapshot.ETag,
                };
            }
            entry.StatusCode = 200;
            entry.ResponseBody = body;
            return body;
        }
    }

    private LocalRestoreRequestStamp? CaptureLocalRestoreRequestStamp(string? method, string url)
    {
        lock (_matchActivationLock)
        {
            if (!string.Equals(method, "GET", StringComparison.OrdinalIgnoreCase) ||
                _stopRequested || !_pendingCrashRestore || _ghostSession is null ||
                _localRestoreIdentityReady is null ||
                !IsExactRestoreMatchUrl(url, _ghostSession.Scid, _ghostSession.TemplateName, _ghostSession.SessionName))
                return null;
            return new LocalRestoreRequestStamp(_localRestoreIdentityGeneration);
        }
    }

    private void CancelLocalRestoreIdentityReadiness()
    {
        lock (_matchActivationLock)
        {
            _localRestoreIdentityGeneration++;
            _blockedLeaveMatchSnapshot = null;
            _localRestoreIdentityReady?.TrySetResult(null);
            _localRestoreIdentityReady = null;
        }
    }

    private void PublishLocalRestoreIdentity()
    {
        // Called after the entire tuple is latched, before background MPSD sync.
        if (_ghostSession is null || !_restoreIdentityLatched || !_ghostSessionGuidUpgraded ||
            string.IsNullOrWhiteSpace(_playerXuid) || string.IsNullOrWhiteSpace(_restoreSubscriptionId) ||
            _restoreChangeTypes.Count == 0 || _restoreObservedSquadMemberCount <= 0)
            return;

        _localRestoreIdentityReady?.TrySetResult(new LocalRestoreIdentity(
            _localRestoreIdentityGeneration, _ghostSession.Scid, _ghostSession.TemplateName,
            _ghostSession.SessionName, _playerXuid, _restoreConnectionGuid, _restoreSubscriptionId,
            _restoreChangeTypes.ToArray(), _restoreObservedSquadMemberCount, _playerGamertag,
            _ghostSession.SavedAt));
    }

    private static bool IsExactRestoreMatchUrl(string url, string scid, string template, string sessionName)
    {
        if (!Uri.TryCreate(url, UriKind.Absolute, out var uri) ||
            !uri.Host.Equals("sessiondirectory.xboxlive.com", StringComparison.OrdinalIgnoreCase))
            return false;

        var segments = uri.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries);
        return segments.Length == 6 &&
            segments[0].Equals("serviceconfigs", StringComparison.OrdinalIgnoreCase) &&
            segments[1].Equals(scid, StringComparison.OrdinalIgnoreCase) &&
            segments[2].Equals("sessionTemplates", StringComparison.OrdinalIgnoreCase) &&
            segments[3].Equals(template, StringComparison.OrdinalIgnoreCase) &&
            segments[4].Equals("sessions", StringComparison.OrdinalIgnoreCase) &&
            segments[5].Equals(sessionName, StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsValidMissingMatchRoster(string body, string playerXuid)
    {
        if (string.IsNullOrWhiteSpace(playerXuid))
            return false;
        try
        {
            if (JsonNode.Parse(body) is not JsonObject root ||
                root["members"] is not JsonObject members || root["membersInfo"] is not JsonObject info)
                return false;

            int count = info["count"]?.GetValue<int>() ?? -1;
            int next = info["next"]?.GetValue<int>() ?? -1;
            int accepted = info["accepted"]?.GetValue<int>() ?? 0;
            int active = info["active"]?.GetValue<int>() ?? 0;
            if (count != members.Count || next < 0 || next == int.MaxValue ||
                members.ContainsKey(next.ToString()) || (next == 0 && count != 0) ||
                accepted < 0 || accepted > count || active < 0 || active > count ||
                members.ContainsKey(((next == 0 ? 1 : next) + 1).ToString()))
                return false;
            foreach (var member in members)
            {
                if (member.Value is not JsonObject value ||
                    value["constants"]?["system"]?["xuid"] is not JsonValue xuid ||
                    !xuid.TryGetValue<string>(out var memberXuid) || string.IsNullOrWhiteSpace(memberXuid) ||
                    string.Equals(memberXuid, playerXuid, StringComparison.Ordinal))
                    return false;
            }

            if (info["first"] is not null)
            {
                int cursor = info["first"]!.GetValue<int>();
                var visited = new HashSet<int>();
                while (cursor != next)
                {
                    if (!visited.Add(cursor) || members[cursor.ToString()] is not JsonObject member ||
                        member["next"] is null)
                        return false;
                    cursor = member["next"]!.GetValue<int>();
                }
                if (visited.Count != count)
                    return false;
            }
            return true;
        }
        catch (Exception ex) when (ex is JsonException or InvalidOperationException or ArgumentException or FormatException or OverflowException)
        {
            return false;
        }
    }

    private bool IsCurrentLocalRestoreIdentity(LocalRestoreIdentity identity, string url) =>
        !_stopRequested && _pendingCrashRestore && _restoreIdentityLatched &&
        identity.Generation == _localRestoreIdentityGeneration &&
        string.Equals(identity.PlayerXuid, _playerXuid, StringComparison.Ordinal) &&
        _ghostSession is not null && _lastMatchSession is not null &&
        IsExactRestoreMatchUrl(url, identity.Scid, identity.TemplateName, identity.SessionName) &&
        IsExactRestoreMatchUrl(url, _ghostSession.Scid, _ghostSession.TemplateName, _ghostSession.SessionName) &&
        IsExactRestoreMatchUrl(url, _lastMatchSession.Scid, _lastMatchSession.TemplateName, _lastMatchSession.SessionName);

    private async Task<LocalRestoreIdentity?> WaitForLocalRestoreIdentityAsync(string url, string body, long requestRestoreGeneration)
    {
        Task<LocalRestoreIdentity?> ready;
        lock (_matchActivationLock)
        {
            if (_stopRequested || !_pendingCrashRestore || _ghostSession is null ||
                _localRestoreIdentityReady is null ||
                requestRestoreGeneration != _localRestoreIdentityGeneration ||
                !IsExactRestoreMatchUrl(url, _ghostSession.Scid, _ghostSession.TemplateName, _ghostSession.SessionName) ||
                !IsValidMissingMatchRoster(body, _playerXuid))
                return null;
            ready = _localRestoreIdentityReady.Task;
        }

        try
        {
            if (!ready.IsCompleted)
                RejoinFixDiagnostics.Info("restore", "Missing-member fallback is waiting up to 2 seconds for MCC's fresh local squad identity; background MPSD sync is independent.");
            var identity = await ready.WaitAsync(TimeSpan.FromSeconds(2));
            lock (_matchActivationLock)
                return identity is not null && IsCurrentLocalRestoreIdentity(identity, url) ? identity : null;
        }
        catch (TimeoutException)
        {
            RejoinFixDiagnostics.Warn("restore", "Fresh local squad identity did not arrive within 2 seconds; returning the missing-member MPSD body unchanged.");
            return null;
        }
    }

    private void ResetRestoreIdentityLatch()
    {
        lock (_matchActivationLock)
        {
            CancelLocalRestoreIdentityReadiness();
            _restoreIdentityLatched = false;
            _restoreIdentitySquadSessionName = "";
            _restoreConnectionGuid = "";
            _restoreSubscriptionId = "";
            _restoreChangeTypes = new List<string>();
            _restoreObservedSquadMemberCount = 0;
            _restoreMpsdRequestHeaders = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (_pendingCrashRestore && !_stopRequested && _ghostSession is not null)
                _localRestoreIdentityReady = new TaskCompletionSource<LocalRestoreIdentity?>(
                    TaskCreationOptions.RunContinuationsAsynchronously);
        }
    }

    private static int ReadObservedSquadMemberCount(string requestBody)
    {
        try
        {
            using var document = JsonDocument.Parse(requestBody);
            var root = document.RootElement;

            if (root.TryGetProperty("membersInfo", out var membersInfo) &&
                membersInfo.TryGetProperty("count", out var countElement) &&
                countElement.TryGetInt32(out int memberCount) &&
                memberCount > 0)
            {
                return memberCount;
            }

            if (root.TryGetProperty("members", out var members) &&
                members.ValueKind == JsonValueKind.Object)
            {
                return members.EnumerateObject().Count();
            }
        }
        catch
        {
        }

        return 0;
    }

    private void TryUpgradeGhostSessionConnectionIdentity(
        string squadUrl,
        string requestBody,
        IReadOnlyDictionary<string, string> requestHeaders)
    {
        lock (_matchActivationLock)
        {
            if (_stopRequested || !_pendingCrashRestore || _ghostSession is null || string.IsNullOrWhiteSpace(requestBody))
                return;

            if (!TryExtractConnectionIdentity(
                    requestBody,
                    out string newGuid,
                    out string newSubscriptionId,
                    out List<string> newChangeTypes) ||
                string.IsNullOrWhiteSpace(newGuid))
            {
                return;
            }

            string squadSessionName = TryGetSessionNameFromUrl(squadUrl);
            if (string.IsNullOrWhiteSpace(squadSessionName))
                return;

            int observedSquadMemberCount = ReadObservedSquadMemberCount(requestBody);

            if (!_restoreIdentityLatched)
            {
                bool isSavedPreCrashSquad =
                    !string.IsNullOrWhiteSpace(_ghostSession.ObservedSquadSessionName) &&
                    string.Equals(
                        _ghostSession.ObservedSquadSessionName,
                        squadSessionName,
                        StringComparison.OrdinalIgnoreCase);
                bool isPreCrashConnectionGuid =
                    !string.IsNullOrWhiteSpace(_ghostSessionOriginalConnectionGuid) &&
                    string.Equals(
                        _ghostSessionOriginalConnectionGuid,
                        newGuid,
                        StringComparison.OrdinalIgnoreCase);
                if (isSavedPreCrashSquad || isPreCrashConnectionGuid)
                {
                    RejoinFixDiagnostics.Warn(
                        "identity",
                        $"Ignored stale post-restart squad write source {squadSessionName[..Math.Min(13, squadSessionName.Length)]}... guid={newGuid}; waiting for a fresh squad session and connection GUID.");
                    return;
                }

                if (string.IsNullOrWhiteSpace(newSubscriptionId) ||
                    newChangeTypes.Count == 0 ||
                    observedSquadMemberCount <= 0 ||
                    !requestHeaders.ContainsKey("Authorization"))
                {
                    RejoinFixDiagnostics.Warn(
                        "identity",
                        $"Ignored incomplete post-restart squad identity source {squadSessionName[..Math.Min(13, squadSessionName.Length)]}... guid={newGuid} subscription={ShortIdentityValue(newSubscriptionId)} changeTypes={FormatChangeTypes(newChangeTypes)} membercount={FormatRestoreMemberCount(observedSquadMemberCount)} authorization={(requestHeaders.ContainsKey("Authorization") ? "present" : "missing")}; waiting for one complete live identity write.");
                    return;
                }

                _restoreIdentityLatched = true;
                _restoreIdentitySquadSessionName = squadSessionName;
                _restoreConnectionGuid = newGuid;
                _restoreSubscriptionId = newSubscriptionId;
                _restoreChangeTypes = new List<string>(newChangeTypes);
                _restoreObservedSquadMemberCount = observedSquadMemberCount;
                _restoreMpsdRequestHeaders = new Dictionary<string, string>(requestHeaders, StringComparer.OrdinalIgnoreCase);
                RejoinFixDiagnostics.Info(
                    "identity",
                    $"Latched first post-restart squad identity source {squadSessionName[..Math.Min(13, squadSessionName.Length)]}... guid={newGuid} subscription={ShortIdentityValue(newSubscriptionId)} changeTypes={FormatChangeTypes(newChangeTypes)} membercount={FormatRestoreMemberCount(observedSquadMemberCount)} with current MPSD authorization context.");
            }
            else
            {
                if (!string.Equals(_restoreIdentitySquadSessionName, squadSessionName, StringComparison.OrdinalIgnoreCase) ||
                    !string.Equals(_restoreConnectionGuid, newGuid, StringComparison.OrdinalIgnoreCase))
                {
                    RejoinFixDiagnostics.Warn(
                        "identity",
                        $"Ignored later squad identity {squadSessionName[..Math.Min(13, squadSessionName.Length)]}... guid={newGuid}; restore remains latched to {_restoreIdentitySquadSessionName[..Math.Min(13, _restoreIdentitySquadSessionName.Length)]}... guid={_restoreConnectionGuid}.");
                    return;
                }

                if (!string.IsNullOrWhiteSpace(newSubscriptionId) &&
                    !string.Equals(_restoreSubscriptionId, newSubscriptionId, StringComparison.OrdinalIgnoreCase))
                {
                    RejoinFixDiagnostics.Warn(
                        "identity",
                        $"Ignored later RTA subscription {ShortIdentityValue(newSubscriptionId)} for the latched squad identity; using {ShortIdentityValue(_restoreSubscriptionId)}.");
                    return;
                }
                if (newChangeTypes.Count > 0 && !ChangeTypesMatch(_restoreChangeTypes, newChangeTypes))
                {
                    RejoinFixDiagnostics.Warn(
                        "identity",
                        $"Ignored later RTA changeTypes={FormatChangeTypes(newChangeTypes)}; using latched changeTypes={FormatChangeTypes(_restoreChangeTypes)}.");
                    return;
                }

                if (observedSquadMemberCount > 0 &&
                    _restoreObservedSquadMemberCount != observedSquadMemberCount)
                {
                    RejoinFixDiagnostics.Warn(
                        "identity",
                        $"Ignored later squad membercount={observedSquadMemberCount}; using first post-restart membercount={_restoreObservedSquadMemberCount}.");
                    return;
                }
            }

            _ghostSession.ConnectionGuid = _restoreConnectionGuid;
            _ghostSession.SubscriptionId = _restoreSubscriptionId;
            _ghostSession.ChangeTypes = new List<string>(_restoreChangeTypes);
            _ghostSession.ObservedSquadMemberCount = _restoreObservedSquadMemberCount;
            if (_lastMatchSession is not null &&
                string.Equals(_lastMatchSession.SessionName, _ghostSession.SessionName, StringComparison.OrdinalIgnoreCase))
            {
                _lastMatchSession.ConnectionGuid = _restoreConnectionGuid;
                _lastMatchSession.SubscriptionId = _restoreSubscriptionId;
                _lastMatchSession.ChangeTypes = new List<string>(_restoreChangeTypes);
                _lastMatchSession.ObservedSquadMemberCount = _restoreObservedSquadMemberCount;
                PersistSavedMatchSessionSnapshot(_lastMatchSession);
            }

            _ghostSessionGuidUpgraded =
                string.IsNullOrWhiteSpace(_ghostSessionOriginalConnectionGuid) ||
                !string.Equals(_ghostSessionOriginalConnectionGuid, _restoreConnectionGuid, StringComparison.OrdinalIgnoreCase);

            bool completeIdentityCaptured =
                _ghostSessionGuidUpgraded &&
                !string.IsNullOrWhiteSpace(_restoreSubscriptionId) &&
                _restoreChangeTypes.Count > 0 &&
                _restoreObservedSquadMemberCount > 0;

            if (completeIdentityCaptured)
            {
                PublishLocalRestoreIdentity();
                int restoreMemberCount = GetObservedSquadMemberCountForRestore();
                if (restoreMemberCount <= 0)
                {
                    RejoinFixDiagnostics.Warn(
                        "restore",
                        "Blocked MPSD sync because the first post-restart squad write did not supply an observed member count; refusing to default the restore to solo.");
                    return;
                }

                StartGhostSessionSyncAfterIdentityCapture(
                    _restoreConnectionGuid,
                    _restoreSubscriptionId,
                    new List<string>(_restoreChangeTypes));
            }
            else if (_ghostSessionGuidUpgraded)
            {
                RejoinFixDiagnostics.Info(
                    "identity",
                    "Latched replacement GUID but the same squad identity has not yet supplied a complete RTA subscription tuple; waiting before MPSD sync.");
            }
        }
    }

    private static string FormatChangeTypes(IEnumerable<string> changeTypes) =>
        string.Join(',', changeTypes.DefaultIfEmpty("missing"));

    private static bool ChangeTypesMatch(IEnumerable<string> left, IEnumerable<string> right)
    {
        var leftValues = left.Where(value => !string.IsNullOrWhiteSpace(value)).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var rightValues = right.Where(value => !string.IsNullOrWhiteSpace(value)).ToHashSet(StringComparer.OrdinalIgnoreCase);
        return leftValues.SetEquals(rightValues);
    }

    private void ResetGhostSessionSync()
    {
        lock (_ghostSessionSyncLock)
        {
            _ghostSessionSyncCancellation?.Cancel();
            _ghostSessionSyncCancellation?.Dispose();
            _ghostSessionSyncCancellation = new CancellationTokenSource();
            _ghostSessionSyncTask = null;
            _ghostSessionSyncIdentityKey = "";
            _ghostSessionSynchronizedBodyReady = new TaskCompletionSource<SynchronizedMatchSnapshot?>(
                TaskCreationOptions.RunContinuationsAsynchronously);
        }
    }

    private void CancelGhostSessionSync()
    {
        lock (_ghostSessionSyncLock)
        {
            _ghostSessionSyncCancellation?.Cancel();
            _ghostSessionSyncCancellation?.Dispose();
            _ghostSessionSyncCancellation = null;
            _ghostSessionSyncTask = null;
            _ghostSessionSyncIdentityKey = "";
            _ghostSessionSynchronizedBodyReady?.TrySetCanceled();
            _ghostSessionSynchronizedBodyReady = null;
        }
    }

    private void StartGhostSessionSyncAfterIdentityCapture(
        string replacementGuid,
        string replacementSubscriptionId,
        List<string> replacementChangeTypes)
    {
        lock (_ghostSessionSyncLock)
        {
            if (_stopRequested || !_pendingCrashRestore ||
                _ghostSession is null ||
                !_ghostSessionGuidUpgraded ||
                string.IsNullOrWhiteSpace(replacementGuid) ||
                string.IsNullOrWhiteSpace(replacementSubscriptionId) ||
                replacementChangeTypes.Count == 0)
            {
                return;
            }

            int restoreMemberCount = GetObservedSquadMemberCountForRestore();
            if (restoreMemberCount <= 0)
                return;

            if (!_restoreMpsdRequestHeaders.ContainsKey("Authorization"))
            {
                RejoinFixDiagnostics.Warn(
                    "restore",
                    "Blocked MPSD sync because the authoritative first post-restart squad write did not contain current MPSD authorization.");
                return;
            }

            string identityKey = $"{replacementGuid}|{replacementSubscriptionId}|{FormatChangeTypes(replacementChangeTypes)}|{restoreMemberCount}";
            if (string.Equals(_ghostSessionSyncIdentityKey, identityKey, StringComparison.OrdinalIgnoreCase))
                return;

            // A new subscription is a new identity generation, even when MCC
            // reuses the same connection GUID.  Never reuse the completed gate
            // from the previous generation: doing so lets the next match GET
            // through before this generation has been PUT and verified in MPSD.
            bool hasPriorIdentityGeneration = !string.IsNullOrWhiteSpace(_ghostSessionSyncIdentityKey);
            if (hasPriorIdentityGeneration)
            {
                // Wake any request waiting on the superseded generation.  The
                // waiter will reacquire the newly-created gate below rather
                // than falling back to the old identity.
                _ghostSessionSynchronizedBodyReady?.TrySetResult(null);
                _ghostSessionSyncCancellation?.Cancel();
                _ghostSessionSyncCancellation?.Dispose();

                _ghostSessionSyncCancellation = new CancellationTokenSource();
                _ghostSessionSynchronizedBodyReady = new TaskCompletionSource<SynchronizedMatchSnapshot?>(
                    TaskCreationOptions.RunContinuationsAsynchronously);
            }
            else
            {
                // ResetGhostSessionSync creates this empty gate before the
                // replacement squad write arrives. Reuse it so a match GET
                // that arrived first waits for the actual replacement identity.
                _ghostSessionSyncCancellation ??= new CancellationTokenSource();
                _ghostSessionSynchronizedBodyReady ??= new TaskCompletionSource<SynchronizedMatchSnapshot?>(
                    TaskCreationOptions.RunContinuationsAsynchronously);
            }
            _ghostSessionSyncIdentityKey = identityKey;
            var synchronizedBodyReady = _ghostSessionSynchronizedBodyReady;
            var currentMpsdRequestHeaders = new Dictionary<string, string>(
                _restoreMpsdRequestHeaders,
                StringComparer.OrdinalIgnoreCase);
            _ghostSessionSyncTask = AutoSyncGhostSessionAsync(
                _ghostSession,
                replacementGuid,
                replacementSubscriptionId,
                replacementChangeTypes,
                restoreMemberCount,
                currentMpsdRequestHeaders,
                synchronizedBodyReady,
                _ghostSessionSyncCancellation.Token);
            _ = _ghostSessionSyncTask.ContinueWith(
                _ => synchronizedBodyReady.TrySetResult(null),
                CancellationToken.None,
                TaskContinuationOptions.ExecuteSynchronously,
                TaskScheduler.Default);

            RejoinFixDiagnostics.Info(
                "restore",
                $"Starting authoritative MPSD sync for {_ghostSession.TemplateName}/{_ghostSession.SessionShort} from squad={_restoreIdentitySquadSessionName[..Math.Min(13, _restoreIdentitySquadSessionName.Length)]}... guid={replacementGuid} subscription={ShortIdentityValue(replacementSubscriptionId)} changeTypes={FormatChangeTypes(replacementChangeTypes)} membercount={FormatRestoreMemberCount(restoreMemberCount)}.");
        }
    }

    private static bool TryExtractConnectionIdentity(
        string requestBody,
        out string connectionGuid,
        out string subscriptionId,
        out List<string> changeTypes)
    {
        connectionGuid = "";
        subscriptionId = "";
        changeTypes = new List<string>();

        if (string.IsNullOrWhiteSpace(requestBody))
            return false;

        try
        {
            using var doc = JsonDocument.Parse(requestBody);
            if (doc.RootElement.TryGetProperty("members", out var members) &&
                members.TryGetProperty("me", out var me) &&
                me.TryGetProperty("properties", out var properties) &&
                properties.TryGetProperty("system", out var system) &&
                system.TryGetProperty("connection", out var connection))
            {
                connectionGuid = connection.GetString() ?? "";
                if (system.TryGetProperty("subscription", out var subscription))
                {
                    if (subscription.TryGetProperty("id", out var id))
                        subscriptionId = id.GetString() ?? "";

                    if (subscription.TryGetProperty("changeTypes", out var types) &&
                        types.ValueKind == JsonValueKind.Array)
                    {
                        changeTypes = types.EnumerateArray()
                            .Where(type => type.ValueKind == JsonValueKind.String)
                            .Select(type => type.GetString() ?? "")
                            .Where(type => !string.IsNullOrWhiteSpace(type))
                            .ToList();
                    }
                }

                return !string.IsNullOrWhiteSpace(connectionGuid);
            }
        }
        catch
        {
            // Fall back to regex for partially-formed bodies.
        }

        var connectionMatch = System.Text.RegularExpressions.Regex.Match(
            requestBody,
            @"""connection"":""([^""]+)""",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        if (connectionMatch.Success)
            connectionGuid = connectionMatch.Groups[1].Value;

        var subscriptionMatch = System.Text.RegularExpressions.Regex.Match(
            requestBody,
            @"""subscription""\s*:\s*\{[^}]*""id""\s*:\s*""([^""]+)""",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        if (subscriptionMatch.Success)
            subscriptionId = subscriptionMatch.Groups[1].Value;

        if (!string.IsNullOrWhiteSpace(subscriptionId))
            changeTypes.Add("everything");

        return !string.IsNullOrWhiteSpace(connectionGuid);
    }

    private static string ShortIdentityValue(string value) =>
        string.IsNullOrWhiteSpace(value)
            ? "missing"
            : value[..Math.Min(8, value.Length)] + "...";

    private static void PersistSavedMatchSessionSnapshot(SavedHandleInfo info)
    {
        try
        {
            var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "HaloMCCToolbox", "RejoinFix");
            Directory.CreateDirectory(dir);
            File.WriteAllText(
                Path.Combine(dir, "last-match-session.json"),
                JsonSerializer.Serialize(info, new JsonSerializerOptions { WriteIndented = true }));
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("guid", $"Failed to persist upgraded connection GUID: {ex.Message}");
            Debug.WriteLine($"[GUID] Failed to persist upgraded connection GUID: {ex.Message}");
        }
    }

    private async Task<string> WaitForCoherentCrashRestoreMatchBodyAsync(
        SessionEventArgs session,
        string authoritativeBody)
    {
        if (!_pendingCrashRestore || _ghostSession is null)
            return authoritativeBody;

        string replacementGuid = GetCurrentGhostConnectionGuid();
        string replacementSubscriptionId = _ghostSession.SubscriptionId;
        int restoreMemberCount = GetObservedSquadMemberCountForRestore();

        if (_ghostSessionGuidUpgraded &&
            !string.IsNullOrWhiteSpace(replacementSubscriptionId) &&
            restoreMemberCount > 0 &&
            MatchMemberHasIdentity(
                authoritativeBody,
                _playerXuid,
                replacementGuid,
                replacementSubscriptionId,
                _restoreChangeTypes,
                restoreMemberCount))
        {
            return authoritativeBody;
        }

        // Only a request which arrived before synchronization may consume the
        // verified snapshot. If MCC publishes a newer identity while this GET is
        // waiting, reacquire the new generation's gate instead of releasing the
        // old GUID/subscription tuple.
        DateTime waitDeadlineUtc = DateTime.UtcNow.AddSeconds(30);
        bool loggedSynchronizationWait = false;
        while (true)
        {
            Task<SynchronizedMatchSnapshot?>? synchronizedBodyTask;
            lock (_ghostSessionSyncLock)
                synchronizedBodyTask = _ghostSessionSynchronizedBodyReady?.Task;

            if (synchronizedBodyTask is null)
                break;

            try
            {
                if (!loggedSynchronizationWait)
                {
                    RejoinFixDiagnostics.Info(
                        "restore",
                        $"Holding first post-restart match GET for {_ghostSession.SessionShort} until GUID and RTA subscription are synchronized.");
                    loggedSynchronizationWait = true;
                }

                TimeSpan remainingWait = waitDeadlineUtc - DateTime.UtcNow;
                if (remainingWait <= TimeSpan.Zero)
                    throw new TimeoutException();

                SynchronizedMatchSnapshot? synchronizedSnapshot =
                    await synchronizedBodyTask.WaitAsync(remainingWait);
                if (synchronizedSnapshot is not null)
                {
                    // The identity can roll while the verification response is
                    // completing. Only release this snapshot if it still matches
                    // the currently captured identity.
                    string currentGuid = GetCurrentGhostConnectionGuid();
                    string currentSubscriptionId = _ghostSession.SubscriptionId;
                    int currentMemberCount = GetObservedSquadMemberCountForRestore();
                    if (_ghostSessionGuidUpgraded &&
                        !string.IsNullOrWhiteSpace(currentSubscriptionId) &&
                        currentMemberCount > 0 &&
                        MatchMemberHasIdentity(
                            synchronizedSnapshot.Body,
                            _playerXuid,
                            currentGuid,
                            currentSubscriptionId,
                            _restoreChangeTypes,
                            currentMemberCount))
                    {
                        ApplySynchronizedMatchMetadata(session, synchronizedSnapshot);
                        RejoinFixDiagnostics.Info(
                            "restore",
                            $"Released match GET for {_ghostSession.SessionShort} with verified post-sync MPSD body and matching ETag.");
                        return synchronizedSnapshot.Body;
                    }

                    // A newer identity generation superseded this snapshot;
                    // reacquire the current gate and continue waiting.
                    continue;
                }

                // The gate was intentionally completed while replacing an
                // identity generation. Loop only if a replacement gate now
                // exists; otherwise synchronization ended without a verified
                // service body and there is nothing further to consume.
                lock (_ghostSessionSyncLock)
                {
                    if (ReferenceEquals(_ghostSessionSynchronizedBodyReady?.Task, synchronizedBodyTask))
                        break;
                }
            }
            catch (TimeoutException)
            {
                RejoinFixDiagnostics.Warn("restore", "Timed out waiting for verified post-sync match body; returning the authoritative MPSD body unchanged.");
                break;
            }
            catch (OperationCanceledException)
            {
                return authoritativeBody;
            }
        }

        RejoinFixDiagnostics.Warn(
            "restore",
            "No verified coherent match snapshot was available; refused synthetic identity repair and returned the authoritative MPSD body unchanged.");
        return authoritativeBody;
    }

    private static void ApplySynchronizedMatchMetadata(
        SessionEventArgs session,
        SynchronizedMatchSnapshot snapshot)
    {
        if (string.IsNullOrWhiteSpace(snapshot.ETag))
            return;

        var responseHeaders = session.HttpClient.Response.Headers;
        responseHeaders.RemoveHeader("ETag");
        responseHeaders.AddHeader("ETag", snapshot.ETag);
    }

    private static bool MatchMemberHasIdentity(
        string body,
        string playerXuid,
        string connectionGuid,
        string subscriptionId,
        IReadOnlyList<string> changeTypes,
        int memberCount)
    {
        try
        {
            if (JsonNode.Parse(body) is not JsonObject root ||
                root["members"] is not JsonObject members)
            {
                return false;
            }

            foreach (var (_, memberNode) in members)
            {
                if (memberNode is not JsonObject member ||
                    member["constants"]?["system"]?["xuid"]?.GetValue<string>() != playerXuid)
                {
                    continue;
                }

                string observedGuid = member["properties"]?["system"]?["connection"]?.GetValue<string>() ?? "";
                string observedSubscription = member["properties"]?["system"]?["subscription"]?["id"]?.GetValue<string>() ?? "";
                var observedChangeTypes = member["properties"]?["system"]?["subscription"]?["changeTypes"] is JsonArray changeTypesArray
                    ? changeTypesArray
                        .Select(node => node?.GetValue<string>() ?? "")
                        .Where(value => !string.IsNullOrWhiteSpace(value))
                        .ToList()
                    : new List<string>();
                JsonNode? memberCountNode = member["properties"]?["custom"]?["membercount"];
                bool memberCountMatches = memberCount > 1
                    ? memberCountNode is not null && memberCountNode.GetValue<int>() == memberCount
                    : memberCountNode is null;
                return string.Equals(observedGuid, connectionGuid, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(observedSubscription, subscriptionId, StringComparison.OrdinalIgnoreCase) &&
                    ChangeTypesMatch(observedChangeTypes, changeTypes) &&
                    memberCountMatches;
            }
        }
        catch
        {
        }

        return false;
    }

    private static bool MatchRosterContainsPlayer(string body, string playerXuid)
    {
        try
        {
            if (JsonNode.Parse(body) is not JsonObject root ||
                root["members"] is not JsonObject members)
            {
                return false;
            }

            return members.Any(member =>
                member.Value is JsonObject memberObject &&
                string.Equals(
                    memberObject["constants"]?["system"]?["xuid"]?.GetValue<string>(),
                    playerXuid,
                    StringComparison.Ordinal));
        }
        catch
        {
            return false;
        }
    }

    private static bool TryRepairDiscoveryPlayer(
        string body,
        string sessionName,
        string playerXuid,
        out string repairedBody)
    {
        repairedBody = body;
        if (string.IsNullOrWhiteSpace(sessionName) || string.IsNullOrWhiteSpace(playerXuid))
            return false;

        try
        {
            if (JsonNode.Parse(body) is not JsonObject root || root["results"] is not JsonArray results)
                return false;

            foreach (var item in results)
            {
                if (item is not JsonObject result ||
                    result["sessionRef"] is not JsonObject sessionRef ||
                    sessionRef["name"] is not JsonValue name ||
                    !name.TryGetValue<string>(out var nameValue) ||
                    !string.Equals(nameValue, sessionName, StringComparison.OrdinalIgnoreCase))
                    continue;

                // Discovery membership belongs on the result, not sessionRef.
                result["xuid"] = playerXuid;
                repairedBody = root.ToJsonString();
                return true;
            }
        }
        catch (Exception ex) when (ex is JsonException or InvalidOperationException or ArgumentException)
        {
        }

        return false;
    }

    private static bool TryReconstructMatchMember(
        string body,
        string playerXuid,
        string connectionGuid,
        string subscriptionId,
        IReadOnlyList<string> changeTypes,
        int restoreMemberCount,
        string gamertag,
        DateTime savedAt,
        out string repairedBody,
        out string memberJson,
        out int memberIndex)
    {
        repairedBody = body;
        memberJson = "";
        memberIndex = -1;
        if (restoreMemberCount <= 0 || string.IsNullOrWhiteSpace(playerXuid) ||
            MatchRosterContainsPlayer(body, playerXuid))
            return false;

        try
        {
            if (JsonNode.Parse(body) is not JsonObject root ||
                root["members"] is not JsonObject members || root["membersInfo"] is not JsonObject info)
                return false;

            int count = info["count"]?.GetValue<int>() ?? -1;
            int next = info["next"]?.GetValue<int>() ?? -1;
            int accepted = info["accepted"]?.GetValue<int>() ?? 0;
            int active = info["active"]?.GetValue<int>() ?? 0;
            if (count != members.Count || next < 0 || members.ContainsKey(next.ToString()) ||
                accepted < 0 || accepted > count || active < 0 || active > count)
                return false;

            // Partial rosters cannot be extended without guessing their missing
            // links. Preserve those responses, including all existing members.
            if (info["first"] is not null)
            {
                int cursor = info["first"]!.GetValue<int>();
                var visited = new HashSet<int>();
                while (cursor != next)
                {
                    if (!visited.Add(cursor) ||
                        members[cursor.ToString()] is not JsonObject member || member["next"] is null)
                        return false;
                    cursor = member["next"]!.GetValue<int>();
                }
                if (visited.Count != count)
                    return false;
            }

            // The historical empty-roster fallback starts at slot 1. A nonempty
            // roster's tail must continue to point at the slot we actually add.
            if (next == 0)
            {
                if (count != 0)
                    return false;
                next = 1;
            }
            int newNext = checked(next + 1);
            if (members.ContainsKey(newNext.ToString()))
                return false;

            var system = new JsonObject { ["active"] = true, ["connection"] = connectionGuid };
            if (!string.IsNullOrWhiteSpace(subscriptionId))
            {
                system["subscription"] = new JsonObject
                {
                    ["id"] = subscriptionId,
                    ["changeTypes"] = JsonSerializer.SerializeToNode(
                        changeTypes.Count > 0 ? changeTypes : new[] { "everything" }),
                };
            }
            var properties = new JsonObject { ["system"] = system };
            if (restoreMemberCount > 1)
                properties["custom"] = new JsonObject { ["membercount"] = restoreMemberCount };

            // Build only a fresh, minimal member. Stale ticket/team/PartyID
            // metadata must never cross into the new live identity.
            var restoredMember = new JsonObject
            {
                ["next"] = newNext,
                ["joinTime"] = savedAt.ToString("O"),
                ["constants"] = new JsonObject
                {
                    ["system"] = new JsonObject { ["xuid"] = playerXuid, ["index"] = next },
                },
                ["properties"] = properties,
                ["gamertag"] = gamertag,
                ["activeTitleId"] = "1144039928",
            };
            members.Add(next.ToString(), restoredMember);
            info["next"] = newNext;
            info["count"] = checked(count + 1);
            info["accepted"] = checked(accepted + 1);
            info["active"] = checked(active + 1);
            if (count == 0)
                info["first"] = next;

            string serializedBody = root.ToJsonString();
            string serializedMember = "\"" + next + "\":" + restoredMember.ToJsonString();
            repairedBody = serializedBody;
            memberJson = serializedMember;
            memberIndex = next;
            return true;
        }
        catch (Exception ex) when (ex is JsonException or InvalidOperationException or ArgumentException or FormatException or OverflowException)
        {
        }

        return false;
    }

    private static string BuildMatchIdentityPutBody(
        string connectionGuid,
        string subscriptionId,
        IReadOnlyCollection<string> changeTypes,
        int restoreMemberCount)
    {
        var properties = new JsonObject
        {
            ["system"] = new JsonObject
            {
                ["active"] = true,
                ["connection"] = connectionGuid,
                ["subscription"] = new JsonObject
                {
                    ["id"] = subscriptionId,
                    ["changeTypes"] = JsonSerializer.SerializeToNode(
                        changeTypes.Count > 0
                            ? changeTypes
                            : new[] { "everything" }),
                },
            },
        };

        // membercount describes party composition. The successful solo captures
        // omit it; party restores must publish the exact pre-crash count.
        if (restoreMemberCount > 1)
        {
            properties["custom"] = new JsonObject
            {
                ["membercount"] = restoreMemberCount,
            };
        }

        return new JsonObject
        {
            ["members"] = new JsonObject
            {
                ["me"] = new JsonObject
                {
                    ["properties"] = properties,
                },
            },
        }.ToJsonString();
    }

    private static string FormatRestoreMemberCount(int restoreMemberCount) =>
        restoreMemberCount > 1
            ? restoreMemberCount.ToString()
            : "omitted(solo)";

    /// <summary>
    /// Synchronizes the saved match only after MCC publishes its complete replacement
    /// connection identity. GUID, RTA subscription, change types, and pre-crash
    /// party membercount are captured as one immutable operation. Solo restores
    /// intentionally omit the party-only membercount field.
    /// </summary>
    private async Task AutoSyncGhostSessionAsync(
        SavedHandleInfo restoreSession,
        string replacementGuid,
        string replacementSubscriptionId,
        List<string> replacementChangeTypes,
        int restoreMemberCount,
        IReadOnlyDictionary<string, string> currentMpsdRequestHeaders,
        TaskCompletionSource<SynchronizedMatchSnapshot?> synchronizedBodyReady,
        CancellationToken cancellationToken)
    {
        const int maxAttempts = 8;

        for (int attempt = 1; attempt <= maxAttempts; attempt++)
        {
            try
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!_pendingCrashRestore ||
                    !_ghostSessionGuidUpgraded ||
                    !string.Equals(GetCurrentGhostConnectionGuid(), replacementGuid, StringComparison.OrdinalIgnoreCase) ||
                    !string.Equals(_ghostSession?.SubscriptionId, replacementSubscriptionId, StringComparison.OrdinalIgnoreCase))
                {
                    RejoinFixDiagnostics.Warn("restore", "Cancelled MPSD sync because crash-restore identity is no longer current.");
                    return;
                }

                using var client = new HttpClient(new HttpClientHandler
                {
                    UseProxy = false,
                    AutomaticDecompression = DecompressionMethods.All,
                });
                using var getReq = new HttpRequestMessage(HttpMethod.Get, restoreSession.SessionUrl);
                AddGhostSessionAuthHeaders(getReq, currentMpsdRequestHeaders);
                using var getResp = await client.SendAsync(getReq, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();

                if (!getResp.IsSuccessStatusCode)
                {
                    RejoinFixDiagnostics.Warn(
                        "restore",
                        $"MPSD sync GET attempt {attempt}/{maxAttempts} returned {(int)getResp.StatusCode} {getResp.StatusCode}.");
                    if (!IsTransientGhostSyncStatus(getResp.StatusCode))
                        return;
                    await DelayGhostSyncRetryAsync(attempt, cancellationToken);
                    continue;
                }

                string etag = getResp.Headers.ETag?.Tag ?? "";
                if (string.IsNullOrEmpty(etag))
                {
                    RejoinFixDiagnostics.Warn("restore", $"MPSD sync GET attempt {attempt}/{maxAttempts} returned no ETag.");
                    await DelayGhostSyncRetryAsync(attempt, cancellationToken);
                    continue;
                }

                string putBody = BuildMatchIdentityPutBody(
                    replacementGuid,
                    replacementSubscriptionId,
                    replacementChangeTypes,
                    restoreMemberCount);

                using var putReq = new HttpRequestMessage(HttpMethod.Put, restoreSession.SessionUrl);
                putReq.Content = new StringContent(putBody, Encoding.UTF8, "application/json");
                putReq.Headers.TryAddWithoutValidation("If-Match", etag);
                AddGhostSessionAuthHeaders(putReq, currentMpsdRequestHeaders);
                using var putResp = await client.SendAsync(putReq, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();


                RejoinFixDiagnostics.Info(
                    "restore",
                    $"MPSD sync PUT attempt {attempt}/{maxAttempts} returned {(int)putResp.StatusCode} {putResp.StatusCode} (guid={replacementGuid}, subscription={ShortIdentityValue(replacementSubscriptionId)}, membercount={FormatRestoreMemberCount(restoreMemberCount)}).");

                if (putResp.IsSuccessStatusCode)
                {
                    _ghostSessionSyncSuccess = true;
                    // The roster now carries MCC's own live connection; ours is no longer needed.
                    ReleaseSeatHold("MCC's replacement connection is in the roster");

                    using var verifyReq = new HttpRequestMessage(HttpMethod.Get, restoreSession.SessionUrl);
                    AddGhostSessionAuthHeaders(verifyReq, currentMpsdRequestHeaders);
                    using var verifyResp = await client.SendAsync(verifyReq, cancellationToken);
                    cancellationToken.ThrowIfCancellationRequested();
                    if (verifyResp.IsSuccessStatusCode)
                    {
                        string verifiedBody = await verifyResp.Content.ReadAsStringAsync(cancellationToken);
                        cancellationToken.ThrowIfCancellationRequested();
                        if (MatchMemberHasIdentity(
                                verifiedBody,
                                _playerXuid,
                                replacementGuid,
                                replacementSubscriptionId,
                                replacementChangeTypes,
                                restoreMemberCount))
                        {
                            synchronizedBodyReady.TrySetResult(new SynchronizedMatchSnapshot(
                                verifiedBody,
                                verifyResp.Headers.ETag?.Tag ?? ""));
                            RejoinFixDiagnostics.Info(
                                "restore",
                                $"Verified authoritative post-sync MPSD identity guid={replacementGuid} subscription={ShortIdentityValue(replacementSubscriptionId)} changeTypes={FormatChangeTypes(replacementChangeTypes)} membercount={FormatRestoreMemberCount(restoreMemberCount)} etag={verifyResp.Headers.ETag?.Tag ?? "missing"}.");
                        }
                        else
                        {
                            RejoinFixDiagnostics.Warn(
                                "restore",
                                "Post-sync MPSD verification did not contain the complete replacement identity; response repair will not treat it as synchronized.");
                        }
                    }
                    else
                    {
                        RejoinFixDiagnostics.Warn(
                            "restore",
                            $"Post-sync MPSD verification GET returned {(int)verifyResp.StatusCode} {verifyResp.StatusCode}; no synthetic response will be substituted.");
                    }

                    OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
                    {
                        Method       = "GHOST[AutoSync-Permanent]",
                        Url          = restoreSession.SessionUrl,
                        Host         = "sessiondirectory.xboxlive.com",
                        Path         = new Uri(restoreSession.SessionUrl).AbsolutePath,
                        RequestBody  = $"Background sync succeeded with replacement guid={replacementGuid} subscription={replacementSubscriptionId} membercount={FormatRestoreMemberCount(restoreMemberCount)}",
                        StatusCode   = (int)putResp.StatusCode,
                        ResponseBody = "PERMANENT: Ghost mode stays ON to support rejoin flow",
                    });
                    return;
                }

                if (!IsTransientGhostSyncStatus(putResp.StatusCode))
                    return;

                await DelayGhostSyncRetryAsync(attempt, cancellationToken);
            }
            catch (OperationCanceledException)
            {
                return;
            }
            catch (Exception ex)
            {
                RejoinFixDiagnostics.Warn("restore", $"MPSD sync attempt {attempt}/{maxAttempts} failed: {ex.Message}");
                if (attempt == maxAttempts)
                    return;
                await DelayGhostSyncRetryAsync(attempt, cancellationToken);
            }
        }
    }

    private static bool IsSameSession(OwedMatchLeave owed, SavedHandleInfo session) =>
        string.Equals(owed.Scid, session.Scid, StringComparison.OrdinalIgnoreCase) &&
        string.Equals(owed.TemplateName, session.TemplateName, StringComparison.OrdinalIgnoreCase) &&
        string.Equals(owed.SessionName, session.SessionName, StringComparison.OrdinalIgnoreCase);

    private void RecordOwedMatchLeave(SavedHandleInfo match)
    {
        lock (_matchActivationLock)
        {
            if (_stopRequested || string.IsNullOrWhiteSpace(_playerXuid) ||
                string.IsNullOrWhiteSpace(match.Scid) || string.IsNullOrWhiteSpace(match.SessionName))
                return;
            _owedMatchLeave = new OwedMatchLeave(
                match.SessionUrl, match.Scid, match.TemplateName, match.SessionName, _playerXuid);
        }
    }

    /// <summary>
    /// Called when a newly confirmed match replaces the saved match. If MCC asked
    /// to leave the previous match and that leave was answered locally, send it
    /// to MPSD now so the player is not left listed in a match MCC has abandoned.
    /// </summary>
    private void PayOwedMatchLeaveAfterTransition(
        SavedHandleInfo? previous,
        SavedHandleInfo current,
        IReadOnlyDictionary<string, string> activationHeaders)
    {
        OwedMatchLeave owed;
        lock (_matchActivationLock)
        {
            if (_owedMatchLeave is null)
                return;
            owed = _owedMatchLeave;

            // MCC re-activated the very session it had asked to leave: it is a
            // member again by its own choice, so nothing is owed.
            if (IsSameSession(owed, current))
            {
                _owedMatchLeave = null;
                return;
            }

            _owedMatchLeave = null;
            if (_stopRequested || previous is null || !IsSameSession(owed, previous) ||
                string.IsNullOrWhiteSpace(owed.PlayerXuid) ||
                !string.Equals(owed.PlayerXuid, _playerXuid, StringComparison.Ordinal) ||
                !string.Equals(owed.PlayerXuid, current.PlayerXuid, StringComparison.Ordinal) ||
                !activationHeaders.ContainsKey("Authorization"))
            {
                RejoinFixDiagnostics.Warn(
                    "restore",
                    $"Dropped deferred leave for {owed.SessionName[..Math.Min(13, owed.SessionName.Length)]}…; it no longer matches the previous saved match, player, or authorization.");
                return;
            }
        }

        var headers = new Dictionary<string, string>(activationHeaders, StringComparer.OrdinalIgnoreCase);
        _ = Task.Run(() => SendOwedMatchLeaveAsync(owed, headers));
    }

    private async Task SendOwedMatchLeaveAsync(OwedMatchLeave owed, Dictionary<string, string> headers)
    {
        const int maxAttempts = 3;
        string shortName = owed.SessionName[..Math.Min(13, owed.SessionName.Length)] + "…";

        for (int attempt = 1; attempt <= maxAttempts; attempt++)
        {
            try
            {
                lock (_matchActivationLock)
                {
                    // Never leave the session that is currently the saved match.
                    if (_stopRequested ||
                        !string.Equals(owed.PlayerXuid, _playerXuid, StringComparison.Ordinal) ||
                        (_lastMatchSession is not null && IsSameSession(owed, _lastMatchSession)))
                    {
                        RejoinFixDiagnostics.Warn("restore", $"Cancelled deferred leave for {shortName}; state changed before it was sent.");
                        return;
                    }
                }

                using var client = new HttpClient(new HttpClientHandler { UseProxy = false })
                {
                    Timeout = TimeSpan.FromSeconds(10),
                };
                using var request = new HttpRequestMessage(HttpMethod.Put, owed.Url);
                request.Content = new StringContent("{\"members\":{\"me\":null}}", Encoding.UTF8, "application/json");
                request.Headers.TryAddWithoutValidation("If-Match", "*");
                AddGhostSessionAuthHeaders(request, headers);
                using var response = await client.SendAsync(request);
                int status = (int)response.StatusCode;

                RejoinFixDiagnostics.Info(
                    "restore",
                    $"Deferred leave for previous match {shortName} attempt {attempt}/{maxAttempts} returned {status} {response.StatusCode}.");
                OnRequestCaptured?.Invoke(this, new ProxyCaptureEntry
                {
                    Method       = "LEAVE[Deferred]",
                    Url          = owed.Url,
                    Host         = "sessiondirectory.xboxlive.com",
                    Path         = new Uri(owed.Url).AbsolutePath,
                    RequestBody  = "Sent the match leave MCC requested earlier, after a different match was confirmed",
                    StatusCode   = status,
                    ResponseBody = $"attempt {attempt}/{maxAttempts}",
                });

                bool transient = response.StatusCode is HttpStatusCode.RequestTimeout or HttpStatusCode.TooManyRequests ||
                    status >= 500;
                if (!transient)
                    return;
            }
            catch (Exception ex)
            {
                RejoinFixDiagnostics.Warn("restore", $"Deferred leave for {shortName} attempt {attempt}/{maxAttempts} failed: {ex.Message}");
            }

            if (attempt < maxAttempts)
                await Task.Delay(TimeSpan.FromMilliseconds(750 * attempt));
        }
    }

    // ── Seat hold ─────────────────────────────────────────────────────────────
    //
    // The match session drops a member about 20 seconds after that member's RTA
    // connection dies, and a dropped member cannot write themselves back (403).
    // Every recorded rejoin that worked had MCC back inside that window. When MCC
    // exits, the Toolbox therefore opens its own RTA connection, writes that
    // connection into the member, and keeps it open until MCC's replacement
    // connection is synchronized or the limit below expires.
    private const int SeatHoldMaxSeconds = 120;
    private const int SeatHoldMaxMatchAgeMinutes = 45;
    private CancellationTokenSource? _seatHoldCts;

    // Caller holds _matchActivationLock.
    private void StartSeatHoldLocked(SavedHandleInfo match)
    {
        ReleaseSeatHoldLocked("superseded by a newer MCC exit");

        if (_stopRequested)
            return;
        if (!match.RequestHeaders.TryGetValue("Authorization", out var authorization) ||
            string.IsNullOrWhiteSpace(authorization))
        {
            RejoinFixDiagnostics.Warn("seat-hold", $"No saved authorization for {match.SessionShort}; cannot hold the seat.");
            return;
        }

        double ageMinutes = (DateTime.UtcNow - match.SavedAt.ToUniversalTime()).TotalMinutes;
        if (ageMinutes > SeatHoldMaxMatchAgeMinutes)
        {
            RejoinFixDiagnostics.Info(
                "seat-hold",
                $"Saved match {match.SessionShort} is {ageMinutes:F0} minutes old; not holding a seat for it.");
            return;
        }

        var cts = new CancellationTokenSource();
        _seatHoldCts = cts;
        var headers = new Dictionary<string, string>(match.RequestHeaders, StringComparer.OrdinalIgnoreCase);
        _ = Task.Run(() => HoldSeatAsync(match, headers, cts));
    }

    // Caller holds _matchActivationLock.
    private void ReleaseSeatHoldLocked(string reason)
    {
        var cts = _seatHoldCts;
        if (cts is null)
            return;

        _seatHoldCts = null;
        RejoinFixDiagnostics.Info("seat-hold", $"Releasing seat hold: {reason}.");
        try { cts.Cancel(); }
        catch (ObjectDisposedException) { }
    }

    private void ReleaseSeatHold(string reason)
    {
        lock (_matchActivationLock)
            ReleaseSeatHoldLocked(reason);
    }

    private bool IsSeatHoldCurrent(CancellationTokenSource cts)
    {
        lock (_matchActivationLock)
            return ReferenceEquals(_seatHoldCts, cts) && !_stopRequested;
    }

    private async Task HoldSeatAsync(
        SavedHandleInfo match,
        IReadOnlyDictionary<string, string> headers,
        CancellationTokenSource cts)
    {
        var released = cts.Token;
        using var limit = CancellationTokenSource.CreateLinkedTokenSource(released);
        limit.CancelAfter(TimeSpan.FromSeconds(SeatHoldMaxSeconds));
        var token = limit.Token;
        using var socket = new System.Net.WebSockets.ClientWebSocket();

        try
        {
            // Direct, never through our own proxy: stopping the proxy must not be what drops it.
            socket.Options.Proxy = null;
            socket.Options.AddSubProtocol("rta.xboxlive.com.V2");
            socket.Options.SetRequestHeader("Authorization", headers["Authorization"]);
            await socket.ConnectAsync(new Uri("wss://rta.xboxlive.com/connect"), token);

            byte[] subscribe = Encoding.UTF8.GetBytes("[1,1,\"https://sessiondirectory.xboxlive.com/connections/\"]");
            await socket.SendAsync(
                new ArraySegment<byte>(subscribe), System.Net.WebSockets.WebSocketMessageType.Text, true, token);

            string connectionId = await ReceiveSeatHoldConnectionIdAsync(socket, token);
            if (string.IsNullOrWhiteSpace(connectionId))
            {
                RejoinFixDiagnostics.Warn("seat-hold", "Xbox did not return a connection ID; seat is not held.");
                return;
            }

            if (!await WriteSeatHoldMemberAsync(match, headers, connectionId, cts, token))
                return;

            RejoinFixDiagnostics.Info(
                "seat-hold",
                $"Holding seat in {match.TemplateName}/{match.SessionShort} with Toolbox connection {connectionId} for up to {SeatHoldMaxSeconds} seconds.");
            SafeRaiseOnRequestCaptured(new ProxyCaptureEntry
            {
                Method = "HOLD[Seat]",
                Url = match.SessionUrl,
                Host = "sessiondirectory.xboxlive.com",
                Path = new Uri(match.SessionUrl).PathAndQuery,
                StatusCode = 200,
            });

            // Keep reading so pings are answered and a server-side close is noticed.
            var buffer = new byte[4096];
            while (socket.State == System.Net.WebSockets.WebSocketState.Open)
            {
                var received = await socket.ReceiveAsync(new ArraySegment<byte>(buffer), token);
                if (received.MessageType == System.Net.WebSockets.WebSocketMessageType.Close)
                {
                    RejoinFixDiagnostics.Warn("seat-hold", "Xbox closed the seat-hold connection; the seat is no longer held.");
                    break;
                }
            }
        }
        catch (OperationCanceledException)
        {
            if (!released.IsCancellationRequested)
            {
                RejoinFixDiagnostics.Warn(
                    "seat-hold",
                    $"Seat hold reached its {SeatHoldMaxSeconds}-second limit without MCC returning; letting Xbox remove the member.");
            }
        }
        catch (Exception ex)
        {
            RejoinFixDiagnostics.Warn("seat-hold", $"Seat hold failed: {ex.GetBaseException().Message}");
        }
        finally
        {
            try
            {
                if (socket.State == System.Net.WebSockets.WebSocketState.Open)
                {
                    using var closing = new CancellationTokenSource(TimeSpan.FromSeconds(2));
                    await socket.CloseOutputAsync(
                        System.Net.WebSockets.WebSocketCloseStatus.NormalClosure, "", closing.Token);
                }
            }
            catch { }

            lock (_matchActivationLock)
            {
                if (ReferenceEquals(_seatHoldCts, cts))
                    _seatHoldCts = null;
            }
            cts.Dispose();
        }
    }

    private void SafeRaiseOnRequestCaptured(ProxyCaptureEntry entry)
    {
        try { OnRequestCaptured?.Invoke(this, entry); }
        catch { }
    }

    private static async Task<string> ReceiveSeatHoldConnectionIdAsync(
        System.Net.WebSockets.ClientWebSocket socket,
        CancellationToken token)
    {
        var buffer = new byte[8192];
        for (int message = 0; message < 5; message++)
        {
            using var text = new MemoryStream();
            System.Net.WebSockets.WebSocketReceiveResult received;
            do
            {
                received = await socket.ReceiveAsync(new ArraySegment<byte>(buffer), token);
                if (received.MessageType == System.Net.WebSockets.WebSocketMessageType.Close)
                    return "";
                text.Write(buffer, 0, received.Count);
            }
            while (!received.EndOfMessage);

            // Subscribe reply: [1, <sequence>, <status>, <subscription>, {"ConnectionId":"…"}]
            try
            {
                using var document = JsonDocument.Parse(text.ToArray());
                var root = document.RootElement;
                if (root.ValueKind != JsonValueKind.Array || root.GetArrayLength() < 5)
                    continue;
                if (root[2].ValueKind == JsonValueKind.Number && root[2].GetInt32() != 0)
                    return "";
                if (root[4].ValueKind == JsonValueKind.Object &&
                    root[4].TryGetProperty("ConnectionId", out var id) &&
                    id.ValueKind == JsonValueKind.String)
                {
                    return id.GetString() ?? "";
                }
            }
            catch (JsonException)
            {
            }
        }

        return "";
    }

    private async Task<bool> WriteSeatHoldMemberAsync(
        SavedHandleInfo match,
        IReadOnlyDictionary<string, string> headers,
        string connectionId,
        CancellationTokenSource cts,
        CancellationToken token)
    {
        const int maxAttempts = 4;
        string subscriptionId = Guid.NewGuid().ToString().ToUpperInvariant();

        using var client = new HttpClient(new HttpClientHandler
        {
            UseProxy = false,
            AutomaticDecompression = DecompressionMethods.All,
        })
        {
            Timeout = TimeSpan.FromSeconds(10),
        };

        for (int attempt = 1; attempt <= maxAttempts; attempt++)
        {
            // Never overwrite MCC's own replacement connection: once the restarted
            // client has published its identity, the normal sync owns the member.
            bool stillNeeded;
            lock (_matchActivationLock)
            {
                stillNeeded = ReferenceEquals(_seatHoldCts, cts) && !_stopRequested &&
                              _pendingCrashRestore && !_ghostSessionGuidUpgraded && !_ghostSessionSyncSuccess;
            }
            if (!stillNeeded)
            {
                RejoinFixDiagnostics.Info("seat-hold", "Seat hold write skipped; MCC's replacement identity is already present.");
                return false;
            }

            using var getRequest = new HttpRequestMessage(HttpMethod.Get, match.SessionUrl);
            AddGhostSessionAuthHeaders(getRequest, headers);
            using var getResponse = await client.SendAsync(getRequest, token);
            string etag = getResponse.Headers.ETag?.Tag ?? "";
            if (getResponse.StatusCode == HttpStatusCode.NoContent)
            {
                RejoinFixDiagnostics.Info("seat-hold", $"Match {match.SessionShort} no longer exists; nothing to hold.");
                return false;
            }
            if (!getResponse.IsSuccessStatusCode || string.IsNullOrEmpty(etag))
            {
                RejoinFixDiagnostics.Warn(
                    "seat-hold",
                    $"Seat hold read attempt {attempt}/{maxAttempts} returned {(int)getResponse.StatusCode} {getResponse.StatusCode}.");
                if (!getResponse.IsSuccessStatusCode && !IsTransientGhostSyncStatus(getResponse.StatusCode))
                    return false;
                await Task.Delay(TimeSpan.FromMilliseconds(400 * attempt), token);
                continue;
            }

            // Party membercount is already in the member and is left untouched.
            string body = BuildMatchIdentityPutBody(connectionId, subscriptionId, new[] { "everything" }, 0);
            using var putRequest = new HttpRequestMessage(HttpMethod.Put, match.SessionUrl);
            putRequest.Content = new StringContent(body, Encoding.UTF8, "application/json");
            putRequest.Headers.TryAddWithoutValidation("If-Match", etag);
            AddGhostSessionAuthHeaders(putRequest, headers);
            using var putResponse = await client.SendAsync(putRequest, token);

            RejoinFixDiagnostics.Info(
                "seat-hold",
                $"Seat hold write attempt {attempt}/{maxAttempts} for {match.SessionShort} returned {(int)putResponse.StatusCode} {putResponse.StatusCode}.");

            if (putResponse.IsSuccessStatusCode)
                return true;
            if (!IsTransientGhostSyncStatus(putResponse.StatusCode))
                return false;

            await Task.Delay(TimeSpan.FromMilliseconds(400 * attempt), token);
        }

        return false;
    }

    private static void AddGhostSessionAuthHeaders(
        HttpRequestMessage request,
        IReadOnlyDictionary<string, string> requestHeaders)
    {
        foreach (var (key, value) in requestHeaders)
        {
            if (key.StartsWith("x-", StringComparison.OrdinalIgnoreCase) ||
                key.Equals("Authorization", StringComparison.OrdinalIgnoreCase))
            {
                request.Headers.TryAddWithoutValidation(key, value);
            }
        }
    }

    private static bool IsTransientGhostSyncStatus(HttpStatusCode statusCode) =>
        statusCode is HttpStatusCode.RequestTimeout or
            HttpStatusCode.Conflict or
            HttpStatusCode.PreconditionFailed or
            HttpStatusCode.TooManyRequests ||
        (int)statusCode >= 500;

    private static Task DelayGhostSyncRetryAsync(int attempt, CancellationToken cancellationToken) =>
        Task.Delay(
            TimeSpan.FromMilliseconds(Math.Min(5000, 500 * Math.Pow(2, attempt - 1))),
            cancellationToken);

    /// <summary>
    /// Reconstructs a PlayFab RequestParty response using cached game server info.
    /// This is used to redirect rejoin attempts to the original game server instead
    /// of letting PlayFab assign a new one after restart.
    /// </summary>
    private string ConstructRequestPartyResponse(GameServerInfo serverInfo)
    {
        var portsJson = string.Join(",", serverInfo.Ports.Select(p =>
            $"{{\"Name\":\"{EscapeJson(p.Name)}\",\"Num\":{p.Num},\"Protocol\":\"{EscapeJson(p.Protocol)}\"}}"));

        var json = $@"{{
  ""code"": 200,
  ""status"": ""OK"",
  ""data"": {{
    ""PartyId"": ""{EscapeJson(serverInfo.PartyId)}"",
    ""ServerId"": ""{EscapeJson(serverInfo.ServerId)}"",
    ""VmId"": ""{EscapeJson(serverInfo.VmId)}"",
    ""IPV4Address"": ""{EscapeJson(serverInfo.IPv4Address)}"",
    ""FQDN"": ""{EscapeJson(serverInfo.FQDN)}"",
    ""Ports"": [{portsJson}],
    ""Region"": ""{EscapeJson(serverInfo.Region)}"",
    ""State"": ""{EscapeJson(serverInfo.State)}"",
    ""ConnectedPlayers"": [],
    ""DTLSCertificateSHA2Thumbprint"": ""{EscapeJson(serverInfo.DTLSCertificateSHA2Thumbprint)}"",
    ""BuildId"": ""{EscapeJson(serverInfo.BuildId)}""
  }}
}}";
        return json;
    }

    /// <summary>Escapes special JSON characters in strings.</summary>
    private static string EscapeJson(string input)
    {
        if (string.IsNullOrEmpty(input)) return "";
        return input
            .Replace("\\", "\\\\")
            .Replace("\"", "\\\"")
            .Replace("\n", "\\n")
            .Replace("\r", "\\r")
            .Replace("\t", "\\t");
    }

    // ── IDisposable ───────────────────────────────────────────────────────────
    public void Dispose() => Stop();
}

public sealed record SmartMatchWaitEstimate(
    string TicketId,
    string HopperName,
    int WaitSeconds,
    int GiveUpSeconds,
    DateTimeOffset CapturedAtUtc,
    double? SearchRank = null);

public sealed record HopperPopulationResult(
    string HopperName,
    int? WaitSeconds,
    int? Population,
    string Error);




