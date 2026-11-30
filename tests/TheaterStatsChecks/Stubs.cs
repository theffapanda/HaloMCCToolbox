namespace HaloToolbox;

// Minimal stand-ins for the app types TheaterPlayerStats.cs touches, so the checks
// never read the user's settings, token, or MCC folder and make no network calls.
internal static class App
{
    public static string ToolboxDataRoot => Path.Combine(AppContext.BaseDirectory, "unused-data-root");
    public static string StatsTokenPath => Path.Combine(ToolboxDataRoot, "stats_token.txt");
    public static string LoadMccInstallationPath() => "";
}

public sealed class TheaterClip
{
    public string GameKey { get; init; } = "";
    public string FileName { get; init; } = "";
}

internal sealed record MatchHistoryData(
    DateTime DatePlayed, int DurationSeconds, bool Won, long Kills, long Deaths, long Assists,
    long Headshots, long Medals, long Score, string HaloTitleId);

internal sealed record MatchHistoryPage(List<MatchHistoryData> Matches, int MaximumPage);

internal static class MatchHistory
{
    internal static Task<MatchHistoryPage> FetchPageAsync(string gamertag, string token, int page, CancellationToken ct)
        => throw new InvalidOperationException("Checks must not call Halo Waypoint.");
}
