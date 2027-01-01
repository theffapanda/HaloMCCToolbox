using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;

namespace HaloToolbox;

/// <summary>One player on the signed-in account's Xbox block list. Gamertag is empty when Xbox returned no name.</summary>
public sealed record BlockedPlayer(string Xuid, string Gamertag)
{
    public string Name => Gamertag.Length > 0 ? Gamertag : "Name not available";
}

public sealed class XboxSignInRejectedException()
    : Exception("Xbox rejected the saved sign-in.");

/// <summary>Reads the signed-in account's own block list from Xbox Live and looks up each gamertag.</summary>
internal static class XboxBlockList
{
    // The name lookup silently drops everything past 500 players in one request, and Xbox answers
    // HTTP 429 after about ten lookups in a few seconds, so ask for as many as one request allows.
    private const int NamesPerRequest = 500;

    internal static async Task<IReadOnlyList<BlockedPlayer>> FetchAsync(
        HttpClient http, string authorization, CancellationToken cancellationToken = default)
    {
        using var list = await SendAsync(http, authorization, HttpMethod.Get,
            "https://privacy.xboxlive.com/users/me/people/avoid", "1", null, cancellationToken);
        var xuids = ParseXuids(list.RootElement);

        var names = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (string[] chunk in xuids.Chunk(NamesPerRequest))
        {
            using var reply = await SendAsync(http, authorization, HttpMethod.Post,
                "https://profile.xboxlive.com/users/batch/profile/settings", "2",
                JsonSerializer.Serialize(new { userIds = chunk, settings = new[] { "Gamertag" } }), cancellationToken);
            ReadNames(reply.RootElement, names);
        }

        return xuids.Select(x => new BlockedPlayer(x, names.GetValueOrDefault(x, "")))
            .OrderBy(x => x.Gamertag.Length == 0)
            .ThenBy(x => x.Gamertag, StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    /// <summary>Puts one player on the block list, or takes them off. Xbox's own list can take 20 seconds to show the change.</summary>
    internal static async Task SetBlockedAsync(
        HttpClient http, string authorization, string xuid, bool blocked, CancellationToken cancellationToken = default)
    {
        if (xuid.Length == 0 || !xuid.All(char.IsAsciiDigit))
            throw new ArgumentException("That player has no valid XUID.");
        using var reply = await SendAsync(http, authorization, blocked ? HttpMethod.Put : HttpMethod.Delete,
            "https://privacy.xboxlive.com/users/me/people/never", "1",
            JsonSerializer.Serialize(new { xuid }), cancellationToken);
    }

    internal static List<string> ParseXuids(JsonElement root)
    {
        var xuids = new List<string>();
        if (root.ValueKind != JsonValueKind.Object ||
            !root.TryGetProperty("users", out var users) || users.ValueKind != JsonValueKind.Array)
            return xuids;
        foreach (var user in users.EnumerateArray())
            if (user.ValueKind == JsonValueKind.Object && user.TryGetProperty("xuid", out var xuid) &&
                xuid.ToString() is { Length: > 0 } id && id.All(char.IsAsciiDigit) && !xuids.Contains(id))
                xuids.Add(id);
        return xuids;
    }

    internal static void ReadNames(JsonElement root, Dictionary<string, string> names)
    {
        if (root.ValueKind != JsonValueKind.Object ||
            !root.TryGetProperty("profileUsers", out var users) || users.ValueKind != JsonValueKind.Array)
            return;
        foreach (var user in users.EnumerateArray())
        {
            if (user.ValueKind != JsonValueKind.Object ||
                !user.TryGetProperty("id", out var id) ||
                !user.TryGetProperty("settings", out var settings) || settings.ValueKind != JsonValueKind.Array)
                continue;
            foreach (var setting in settings.EnumerateArray())
                if (setting.ValueKind == JsonValueKind.Object &&
                    setting.TryGetProperty("id", out var name) && name.ToString() == "Gamertag" &&
                    setting.TryGetProperty("value", out var value) && value.ToString() is { Length: > 0 } gamertag)
                    names[id.ToString()] = gamertag;
        }
    }

    private static async Task<JsonDocument> SendAsync(
        HttpClient http, string authorization, HttpMethod method, string url, string contractVersion,
        string? body, CancellationToken cancellationToken)
    {
        using var request = new HttpRequestMessage(method, url);
        request.Headers.TryAddWithoutValidation("Authorization", authorization);
        request.Headers.TryAddWithoutValidation("X-Xbl-Contract-Version", contractVersion);
        request.Headers.TryAddWithoutValidation("Accept", "application/json");
        if (body is not null)
            request.Content = new StringContent(body, Encoding.UTF8, "application/json");
        using var response = await http.SendAsync(request, cancellationToken);
        if (response.StatusCode == HttpStatusCode.Unauthorized)
            throw new XboxSignInRejectedException();
        if (response.StatusCode == HttpStatusCode.TooManyRequests)
            throw new HttpRequestException("Xbox Live is limiting requests right now. Wait a minute and try again.", null, response.StatusCode);
        if (!response.IsSuccessStatusCode)
            throw new HttpRequestException($"Xbox Live returned HTTP {(int)response.StatusCode}.");
        // Changes to the list answer with an empty body.
        string text = await response.Content.ReadAsStringAsync(cancellationToken);
        return JsonDocument.Parse(string.IsNullOrWhiteSpace(text) ? "{}" : text);
    }
}
