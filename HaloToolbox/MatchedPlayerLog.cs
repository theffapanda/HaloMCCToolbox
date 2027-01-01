using System.IO;
using System.Text.Json;

namespace HaloToolbox;

/// <summary>A player seen in one of this user's matchmaking lobbies. LastMatchedUtc is null when they were seen before dates were kept.</summary>
public sealed record MatchedPlayer(string Xuid, string Gamertag, DateTime? LastMatchedUtc);

/// <summary>Remembers when each player was last seen in a matchmaking lobby, across restarts.</summary>
internal sealed class MatchedPlayerLog
{
    // A lobby reports its players every few seconds; a newer time is only worth a disk write this often.
    private static readonly TimeSpan SaveEvery = TimeSpan.FromMinutes(2);

    private readonly string _file;
    private readonly object _lock = new();
    private readonly Dictionary<string, DateTime> _lastMatched = new(StringComparer.Ordinal);
    private DateTime _savedAt = DateTime.MinValue;

    internal MatchedPlayerLog(string file)
    {
        _file = file;
        try
        {
            if (File.Exists(file) &&
                JsonSerializer.Deserialize<Dictionary<string, DateTime>>(File.ReadAllText(file)) is { } saved)
                foreach (var (xuid, when) in saved)
                    _lastMatched[xuid] = when.ToUniversalTime();
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException) { }
    }

    internal void Seen(IEnumerable<string> xuids, DateTime nowUtc)
    {
        string? json = null;
        lock (_lock)
        {
            bool someoneNew = false;
            foreach (string xuid in xuids)
            {
                someoneNew |= !_lastMatched.ContainsKey(xuid);
                _lastMatched[xuid] = nowUtc;
            }
            if (someoneNew || nowUtc - _savedAt >= SaveEvery)
            {
                _savedAt = nowUtc;
                json = JsonSerializer.Serialize(_lastMatched);
            }
        }

        if (json is null)
            return;
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(_file)!);
            File.WriteAllText(_file, json);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
    }

    internal Dictionary<string, DateTime> Snapshot()
    {
        lock (_lock)
            return new Dictionary<string, DateTime>(_lastMatched, StringComparer.Ordinal);
    }
}
