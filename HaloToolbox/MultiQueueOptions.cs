using System.IO;
using System.Text.Json;

namespace HaloToolbox;

/// <summary>
/// What the player picked on the Multi Queue tab. Queues are grouped in sections that can be switched off without losing their ticks.
/// A section's ticks and each queue's modes have presets. A change always belongs to the preset that is showing.
/// </summary>
internal sealed class MultiQueueOptions
{
    public const string Ranked = "ranked", Firefight = "firefight", Social = "social";
    public static readonly string[] Sections = [Ranked, Firefight, Social];
    public const int FirstPresets = 3, MaxPresets = 12, MaxName = 24;

    /// <summary>
    /// The file. Queues and Modes are what is in use now, and all that versions before the presets know.
    /// Presets is keyed by section (queue keys) or by queue (modes). A null preset was never changed here.
    /// </summary>
    private sealed record Saved(string[]? Queues, Dictionary<string, string[]>? Modes, Dictionary<string, string[]?[]>? Presets = null,
        Dictionary<string, int>? Showing = null, string[]? Off = null, string[]? Closed = null, Dictionary<string, string?[]>? Names = null,
        int? Volume = null, bool Muted = false);

    /// <summary>Picks is null until the player changes this preset. Name is null until they name it.</summary>
    private sealed record Preset(HashSet<string>? Picks, string? Name)
    {
        public HashSet<string>? Picks { get; set; } = Picks;
        public string? Name { get; set; } = Name;
    }

    private readonly Dictionary<string, List<Preset>> _presets = [];
    private readonly Dictionary<string, int> _showing = [];
    private readonly HashSet<string> _off = [], _closed = [];
    private int _volume = 100;

    /// <summary>How loud the match found sound is, from 0 to 100.</summary>
    public int Volume { get => _volume; set => _volume = Math.Clamp(value, 0, 100); }

    /// <summary>A muted sound keeps its volume for when it is turned back on.</summary>
    public bool Muted { get; set; }

    /// <summary>The volume to play at: 0 while muted.</summary>
    public int SoundLevel => Muted ? 0 : Volume;

    public static string SectionOf(DualQueue.SocialQueue queue) =>
        queue.Ranked ? Ranked : queue.Key.StartsWith("firefight", StringComparison.Ordinal) ? Firefight : Social;

    /// <param name="json">The saved file, or null for a first start.</param>
    /// <param name="oldSelection">Queue keys from a version that had no modes yet.</param>
    public MultiQueueOptions(string? json = null, string[]? oldSelection = null)
    {
        Saved? saved = null;
        try { if (json is not null) saved = JsonSerializer.Deserialize<Saved>(json); }
        catch (JsonException) { }
        string[] queues = saved?.Queues ?? oldSelection ?? ["4v4", "8v8"];
        foreach (string section in Sections)
            _presets[section] = Read(saved, section, [.. DualQueue.All.Where(q => SectionOf(q) == section && queues.Contains(q.Key)).Select(q => q.Key)]);
        foreach (var queue in DualQueue.All.Where(q => !q.Ranked))
            _presets[queue.Key] = Read(saved, queue.Key, saved?.Modes?.GetValueOrDefault(queue.Key));
        foreach (var (key, index) in saved?.Showing ?? [])
            if (_presets.ContainsKey(key) && index >= 0 && index < _presets[key].Count) _showing[key] = index;
        _off.UnionWith(Sections.Intersect(saved?.Off ?? []));
        _closed.UnionWith(Sections.Intersect(saved?.Closed ?? []));
        (Volume, Muted) = (saved?.Volume ?? 100, saved?.Muted ?? false);
    }

    // Choices from before the presets go into every preset, so none starts empty.
    private static List<Preset> Read(Saved? saved, string key, string[]? before)
    {
        var stored = saved?.Presets?.GetValueOrDefault(key);
        if (stored is not { Length: > 0 }) stored = [.. Enumerable.Repeat(before, FirstPresets)];
        var names = saved?.Names?.GetValueOrDefault(key);
        return [.. stored.Take(MaxPresets).Select((picks, i) => new Preset(picks is null ? null : [.. picks], Tidy(names?.ElementAtOrDefault(i))))];
    }

    private static string? Tidy(string? name)
    {
        name = name?.Trim();
        return string.IsNullOrEmpty(name) ? null : name.Length > MaxName ? name[..MaxName].TrimEnd() : name;
    }

    public string ToJson() => JsonSerializer.Serialize(new Saved([.. InUse], ModesInUse,
        _presets.ToDictionary(p => p.Key, p => p.Value.Select(preset => preset.Picks?.Order(StringComparer.Ordinal).ToArray()).ToArray()), _showing, [.. _off], [.. _closed],
        _presets.Where(p => p.Value.Any(preset => preset.Name is not null)).ToDictionary(p => p.Key, p => p.Value.Select(preset => preset.Name).ToArray()),
        Volume, Muted));

    /// <summary>Which preset of a section or queue is showing, from 0.</summary>
    public int Showing(string key) => _showing.GetValueOrDefault(key);

    /// <summary>Goes to the next or previous preset. After the last comes the first.</summary>
    public void Turn(string key, int by) => _showing[key] = (Showing(key) + by + Count(key)) % Count(key);

    public int Count(string key) => _presets[key].Count;

    private Preset Current(string key) => _presets[key][Showing(key)];

    /// <summary>The name the player gave the preset that is showing, or its number.</summary>
    public string NameOf(string key) => Current(key).Name ?? $"PRESET {Showing(key) + 1}";

    /// <summary>An empty name brings the number back.</summary>
    public void Rename(string key, string name) => Current(key).Name = Tidy(name) is { } tidy && tidy != $"PRESET {Showing(key) + 1}" ? tidy : null;

    /// <summary>Saves a copy of the preset that is showing as a new one, and shows that.</summary>
    public bool Add(string key)
    {
        if (Count(key) >= MaxPresets) return false;
        _presets[key].Add(new Preset(Current(key).Picks is { } picks ? [.. picks] : null, null));
        _showing[key] = Count(key) - 1;
        return true;
    }

    /// <summary>Deletes the preset that is showing. The last one stays.</summary>
    public bool Remove(string key)
    {
        if (Count(key) < 2) return false;
        _presets[key].RemoveAt(Showing(key));
        _showing[key] = Math.Min(Showing(key), Count(key) - 1);
        return true;
    }

    public bool IsOn(string section) => !_off.Contains(section);
    public bool IsOpen(string section) => !_closed.Contains(section);

    /// <summary>A section that is off is not searched. Its ticks stay, and it folds away.</summary>
    public void SetOn(string section, bool on)
    {
        if (on) _off.Remove(section); else _off.Add(section);
        SetOpen(section, on);
    }

    public void SetOpen(string section, bool open)
    {
        if (open) _closed.Remove(section); else _closed.Add(section);
    }

    /// <summary>The ticked queues of a section, also while it is off.</summary>
    public IReadOnlySet<string> Ticked(string section) => Current(section).Picks ?? [];

    public void Tick(DualQueue.SocialQueue queue, bool on)
    {
        string section = SectionOf(queue);
        var ticked = Current(section).Picks ??= [];
        if (on) ticked.Add(queue.Key); else ticked.Remove(queue.Key);
    }

    /// <summary>The modes picked for a queue, or null when the player never changed this preset.</summary>
    public IReadOnlySet<string>? Modes(DualQueue.SocialQueue queue) => queue.Ranked ? null : Current(queue.Key).Picks;

    public void SetModes(DualQueue.SocialQueue queue, IEnumerable<string> modes) => Current(queue.Key).Picks = [.. modes];

    /// <summary>The queues to search: ticked, in a section that is on.</summary>
    public IEnumerable<string> InUse => DualQueue.All.Where(q => IsOn(SectionOf(q)) && Ticked(SectionOf(q)).Contains(q.Key)).Select(q => q.Key);

    public Dictionary<string, string[]> ModesInUse => DualQueue.All.Where(q => Modes(q) is not null).ToDictionary(q => q.Key, q => Modes(q)!.Order(StringComparer.Ordinal).ToArray());
}
