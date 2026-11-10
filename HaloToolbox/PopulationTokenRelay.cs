using System.IO;
using System.Globalization;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace HaloToolbox;

public sealed record PopulationAuthorizationSnapshot(
    string Authorization,
    string ServiceConfigurationId,
    DateTimeOffset CapturedAtUtc,
    DateTimeOffset? NotAfterUtc);

internal sealed record PopulationTokenRelaySettings(
    bool Enabled,
    string Endpoint,
    string RelayKey)
{
    private static readonly string SettingsPath = Path.Combine(
        App.ToolboxDataRoot,
        "population-token-relay.json");

    public static PopulationTokenRelaySettings Load()
    {
        try
        {
            if (!File.Exists(SettingsPath))
                return new(false, "", "");

            StoredSettings? stored = JsonSerializer.Deserialize<StoredSettings>(
                File.ReadAllText(SettingsPath));
            if (stored is null)
                return new(false, "", "");

            string relayKey = string.IsNullOrWhiteSpace(stored.ProtectedRelayKey)
                ? ""
                : Encoding.UTF8.GetString(ProtectedData.Unprotect(
                    Convert.FromBase64String(stored.ProtectedRelayKey),
                    optionalEntropy: null,
                    DataProtectionScope.CurrentUser));
            return new(stored.Enabled, stored.Endpoint?.Trim() ?? "", relayKey);
        }
        catch
        {
            return new(false, "", "");
        }
    }

    public void Save()
    {
        Directory.CreateDirectory(App.ToolboxDataRoot);
        string protectedRelayKey = string.IsNullOrWhiteSpace(RelayKey)
            ? ""
            : Convert.ToBase64String(ProtectedData.Protect(
                Encoding.UTF8.GetBytes(RelayKey),
                optionalEntropy: null,
                DataProtectionScope.CurrentUser));
        var stored = new StoredSettings
        {
            Enabled = Enabled,
            Endpoint = Endpoint.Trim(),
            ProtectedRelayKey = protectedRelayKey,
        };
        string temporaryPath = SettingsPath + ".tmp";
        File.WriteAllText(temporaryPath, JsonSerializer.Serialize(stored));
        File.Move(temporaryPath, SettingsPath, overwrite: true);
    }

    private sealed class StoredSettings
    {
        public bool Enabled { get; set; }
        public string Endpoint { get; set; } = "";
        public string ProtectedRelayKey { get; set; } = "";
    }
}

internal sealed record PopulationTokenRelayResult(bool Success, string Message);

internal sealed class PopulationTokenRelay : IDisposable
{
    private readonly HttpClient _client;
    private readonly SemaphoreSlim _sendLock = new(1, 1);
    private string _lastSuccessfulFingerprint = "";

    public PopulationTokenRelay() : this(new HttpClient(new HttpClientHandler
    {
        UseProxy = false,
        // Custom authentication headers and POST credentials must never follow redirects.
        AllowAutoRedirect = false,
    })) { }

    internal PopulationTokenRelay(HttpClient client)
    {
        _client = client;
        _client.Timeout = TimeSpan.FromSeconds(10);
        _client.MaxResponseContentBufferSize = 16 * 1024;
    }

    public async Task<PopulationTokenRelayResult> SendAsync(
        PopulationTokenRelaySettings settings,
        PopulationAuthorizationSnapshot snapshot,
        bool force,
        CancellationToken cancellationToken = default)
    {
        if (!settings.Enabled)
            return new(false, "Website relay is off. The existing site token is unchanged.");
        if (!Uri.TryCreate(settings.Endpoint, UriKind.Absolute, out Uri? endpoint) ||
            !string.Equals(endpoint.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase) ||
            endpoint.UserInfo.Length != 0 || endpoint.Fragment.Length != 0)
        {
            return new(false, "Enter a valid HTTPS relay URL.");
        }
        if (string.IsNullOrWhiteSpace(settings.RelayKey) || settings.RelayKey.Length > 4096 ||
            settings.RelayKey.Any(char.IsControl))
            return new(false, "Enter the website relay key.");
        if (snapshot.NotAfterUtc is null)
            return new(false, "Waiting for the matching XSTS NotAfter value; authorization was not relayed.");
        if (snapshot.NotAfterUtc <= DateTimeOffset.UtcNow)
            return new(false, "The captured authorization has expired. Capture a fresh token before sending.");
        if (!snapshot.Authorization.StartsWith("XBL3.0 ", StringComparison.Ordinal) ||
            snapshot.Authorization.Length is < 100 or > 8192 || snapshot.Authorization.Any(char.IsControl) ||
            !Guid.TryParseExact(snapshot.ServiceConfigurationId, "D", out _))
            return new(false, "The captured population authorization is invalid; nothing was sent.");

        string fingerprint = Convert.ToHexString(SHA256.HashData(
            Encoding.UTF8.GetBytes(endpoint.AbsoluteUri + "\n" + settings.RelayKey + "\n" + snapshot.Authorization + "\n" + snapshot.ServiceConfigurationId + "\n" + snapshot.NotAfterUtc.Value.ToUniversalTime().ToString("O", CultureInfo.InvariantCulture))));
        if (!force && string.Equals(fingerprint, _lastSuccessfulFingerprint, StringComparison.Ordinal))
            return new(true, "This MCC authorization is already on the website.");

        try { await _sendLock.WaitAsync(cancellationToken); }
        catch (OperationCanceledException) { return new(false, "Website relay cancelled."); }
        try
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (snapshot.NotAfterUtc <= DateTimeOffset.UtcNow)
                return new(false, "The captured authorization expired while waiting; nothing was sent.");
            if (!force && string.Equals(fingerprint, _lastSuccessfulFingerprint, StringComparison.Ordinal))
                return new(true, "This MCC authorization is already on the website.");

            using var request = new HttpRequestMessage(HttpMethod.Post, endpoint);
            request.Headers.Add("X-MCC-Relay-Key", settings.RelayKey);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new
                {
                    authorization = snapshot.Authorization,
                    scid = snapshot.ServiceConfigurationId,
                    captured_at = snapshot.CapturedAtUtc.ToUnixTimeSeconds(),
                    not_after = snapshot.NotAfterUtc.Value.ToUniversalTime().ToString("O", CultureInfo.InvariantCulture),
                }),
                Encoding.UTF8,
                "application/json");
            using HttpResponseMessage response = await _client.SendAsync(request, cancellationToken);
            if (!response.IsSuccessStatusCode)
            {
                // Neither an error body nor a reason phrase is safe to copy to logs:
                // a server can echo the submitted key or Xbox authorization.
                return new(false, (int)response.StatusCode is >= 300 and < 400
                    ? "The relay URL redirected. Nothing was forwarded; use the website's final HTTPS relay URL."
                    : $"Website rejected the relay (HTTP {(int)response.StatusCode}).");
            }

            using var acknowledgement = JsonDocument.Parse(await response.Content.ReadAsStringAsync(cancellationToken));
            if (acknowledgement.RootElement.ValueKind != JsonValueKind.Object ||
                !acknowledgement.RootElement.TryGetProperty("ok", out var ok) || ok.ValueKind != JsonValueKind.True ||
                !acknowledgement.RootElement.TryGetProperty("stored", out var stored) ||
                stored.ValueKind is not (JsonValueKind.True or JsonValueKind.False))
                return new(false, "The website did not acknowledge the authorization; check the relay URL.");

            _lastSuccessfulFingerprint = fingerprint;
            return new(true, stored.GetBoolean()
                ? $"Authorization relayed at {DateTimeOffset.Now:t} (HTTP {(int)response.StatusCode})."
                : "The website kept its existing authorization with an equal or later expiry.");
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            return new(false, "Website relay timed out.");
        }
        catch (OperationCanceledException)
        {
            return new(false, "Website relay cancelled.");
        }
        catch (Exception)
        {
            return new(false, "Website relay failed. Check the HTTPS endpoint and connection; response details were withheld to protect credentials.");
        }
        finally
        {
            _sendLock.Release();
        }
    }

    public void Dispose()
    {
        _client.Dispose();
    }
}
