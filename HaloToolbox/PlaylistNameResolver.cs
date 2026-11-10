using System.Buffers.Binary;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace HaloToolbox;

internal sealed record PlaylistName(string DisplayName, string OriginalTitle, string Source, bool IsResolved)
{
    public PlaylistMatchSettings MatchSettings { get; init; } = PlaylistMatchSettings.Unavailable("Match settings unavailable.");
}

/// <summary>
/// A read-only snapshot of names for one playlist reload and installation root.
/// Cache lifetime is deliberately limited to a reload, including unsuccessful lookups.
/// </summary>
internal sealed class PlaylistNameResolver
{
    private readonly string _root;
    private readonly Dictionary<string, PlaylistName> _variants = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _mapTitles = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, Dictionary<uint, string>> _locales = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _overrides = new(StringComparer.OrdinalIgnoreCase);
    private static readonly UTF8Encoding StrictUtf8 = new(false, true);
    private static readonly UnicodeEncoding StrictUtf16 = new(false, false, true);
    private static readonly HashSet<string> Acronyms = new(StringComparer.OrdinalIgnoreCase)
    {
        "CTF", "FFA", "SWAT", "BTB", "MLG", "BR", "AR", "DMR", "VIP", "KOTH", "TU",
        "ODST", "ONI", "HQ", "UNSC", "MCC", "CE", "TL-34", "PVE", "PVP"
    };

    public PlaylistNameResolver(string installationRoot)
    {
        _root = Path.GetFullPath(installationRoot);
        try
        {
            var career = XDocument.Load(Path.Combine(_root, "data", "careerdb", "careerdb.xml"));
            foreach (var map in career.Descendants("Map").Where(x => x.Parent?.Name.LocalName is "MPMaps" or "FFMaps"))
            {
                var id = (string?)map.Attribute("builtInMapId");
                var title = (string?)map.Attribute("title");
                if (!string.IsNullOrWhiteSpace(id) && !string.IsNullOrWhiteSpace(title))
                    _mapTitles[MapKey(id, (string?)map.Attribute("insertionPoint") ?? "")] = title;
            }
        }
        catch (Exception ex) when (IsReadFailure(ex)) { /* Use an explicit fallback when optional data is unavailable. */ }

        try
        {
            var overrides = XDocument.Load(Path.Combine(_root, "data", "ui", "Localization", "localized_string_overrides.xml"));
            foreach (var item in overrides.Descendants("language")
                         .Where(x => string.Equals((string?)x.Attribute("name"), "English", StringComparison.OrdinalIgnoreCase))
                         .Elements("entry"))
            {
                var key = (string?)item.Attribute("key");
                var value = (string?)item.Attribute("value");
                if (key is not null && value is not null) _overrides[key] = value;
            }
        }
        catch (Exception ex) when (IsReadFailure(ex)) { }
    }

    public PlaylistName ResolveMap(string game, string mapId, string insertionPoint)
    {
        // Firefight arenas can share a campaign map. Never discard the insertion point.
        if (_mapTitles.TryGetValue(MapKey(mapId, insertionPoint), out var key)
            || _mapTitles.TryGetValue(MapKey(mapId, ""), out key))
        {
            var title = Translate(game, key);
            if (!string.IsNullOrWhiteSpace(title))
                return new(NormalizeTitle(title), key, "Career database + English localization", true);
        }
        var raw = Regex.Replace(mapId, @"^_map_id_[^_]+_", "", RegexOptions.IgnoreCase);
        var fallback = FormatIdentifier(raw);
        if (!string.IsNullOrWhiteSpace(insertionPoint)) fallback += $" (insertion {insertionPoint})";
        return new(fallback, mapId, "Base-map name unavailable; formatted identifier", false);
    }

    public PlaylistName ResolveVariant(string game, string id, bool mapVariant)
    {
        var cacheKey = $"{game}|{mapVariant}|{id}";
        if (_variants.TryGetValue(cacheKey, out var cached)) return cached;
        var directory = ContentDirectory(game);
        var folder = mapVariant ? "hopper_map_variants" : "hopper_game_variants";
        var extension = mapVariant ? ".mvar" : ".bin";
        var relative = $"{directory}/{folder}/{id}{extension}";
        PlaylistName result;
        if (string.IsNullOrWhiteSpace(id))
            result = new(mapVariant ? "No map variant specified" : "Unspecified game type", "", "Not specified in playlist", false);
        else if (directory is null || !IsSafeIdentifier(id))
            result = new(FormatIdentifier(id), id, "Invalid variant reference; formatted identifier", false);
        else
        {
            try
            {
                var bytes = ReadBoundedFile(Path.Combine(_root, directory, folder, id + extension), 4 * 1024 * 1024);
                var embedded = ReadVariantTitle(bytes, game, mapVariant);
                var translated = embedded is null ? null : Translate(game, embedded);
                result = !string.IsNullOrWhiteSpace(translated)
                    ? new(mapVariant && !embedded!.StartsWith('$') ? translated : NormalizeTitle(translated),
                        embedded!, relative, true)
                    : new(FormatIdentifier(id), embedded ?? id,
                        $"{relative} — {(embedded is null ? "unsupported or malformed metadata" : "unresolved localization key")}; formatted identifier", false);
                if (!mapVariant) result = result with { MatchSettings = PlaylistMatchSettingsReader.Read(bytes, game) };
            }
            catch (Exception ex) when (IsReadFailure(ex))
            {
                result = new(FormatIdentifier(id), id, $"{relative} — file unavailable; formatted identifier", false);
            }
        }
        _variants[cacheKey] = result;
        return result;
    }

    public string? Translate(string game, string value)
    {
        if (!value.StartsWith('$')) return value;
        var key = value[1..];
        if (_overrides.TryGetValue(key, out var overridden)) return overridden;
        var hash = HashKey(key);
        var table = game switch
        {
            "halo1" => "Halo1", "halo2" => "Halo2", "halo2a" => "Halo2A", "halo3" => "Halo3",
            "halo3odst" => "Halo3ODST", "halo4" => "Halo4", "haloreach" => "HaloReach", _ => "Global"
        };
        if (Locale(table).TryGetValue(hash, out var title)) return title;
        return Locale("Global").GetValueOrDefault(hash);
    }

    private Dictionary<uint, string> Locale(string table)
    {
        if (_locales.TryGetValue(table, out var cached)) return cached;
        Dictionary<uint, string> result;
        try
        {
            result = ReadLocalization(ReadBoundedFile(Path.Combine(_root, "data", "ui", "Localization", $"EN_{table}.bin"), 16 * 1024 * 1024));
        }
        catch (Exception ex) when (IsReadFailure(ex)) { result = new(); }
        _locales[table] = result;
        return result;
    }

    internal static string? ContentDirectory(string game) => game switch
    {
        "halo2a" => "groundhog",
        "halo1" or "halo2" or "halo3" or "halo3odst" or "halo4" or "haloreach" => game,
        _ => null
    };

    internal static string InferGame(string mapId, string gameVariant)
    {
        foreach (var game in new[] { "haloreach", "groundhog", "halo2a", "halo3odst", "halo1", "halo2", "halo3", "halo4" })
            if (mapId.StartsWith($"_map_id_{game}_", StringComparison.OrdinalIgnoreCase))
                return game == "groundhog" ? "halo2a" : game;
        foreach (var (prefix, game) in new[] { ("hr_", "haloreach"), ("h2a_", "halo2a"), ("odst_", "halo3odst"),
                     ("h1_", "halo1"), ("h2_", "halo2"), ("h3_", "halo3"), ("h4_", "halo4") })
            if (gameVariant.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) return game;
        return "unknown";
    }

    private static string MapKey(string id, string insertion) => $"{id}|{insertion}";
    private static bool IsSafeIdentifier(string id) => id.Length <= 200 && id is not "." and not ".."
        && id.IndexOfAny(Path.GetInvalidFileNameChars()) < 0 && !id.Contains('/') && !id.Contains('\\');
    private static bool IsReadFailure(Exception ex) => ex is IOException or UnauthorizedAccessException
        or System.Xml.XmlException or DecoderFallbackException;

    private static byte[] ReadBoundedFile(string path, int maximumLength)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        if (stream.Length > maximumLength) throw new InvalidDataException("Metadata file exceeds its size limit.");
        var bytes = new byte[(int)stream.Length];
        stream.ReadExactly(bytes);
        return bytes;
    }

    internal static string? ReadVariantTitle(ReadOnlySpan<byte> bytes, string game, bool mapVariant)
    {
        if (!mapVariant && game == "halo1" && bytes.Length == 1160) return ReadTitle(bytes, 0, 48, 0, true);
        if (!mapVariant && game == "halo2" && bytes.Length == 1312) return ReadTitle(bytes, 4, 64, 0, true);
        if (bytes.Length < 48 || !bytes[..4].SequenceEqual("_blf"u8)
            || BinaryPrimitives.ReadUInt32BigEndian(bytes[4..]) != 48
            || BinaryPrimitives.ReadUInt16BigEndian(bytes[8..]) != 1
            || BinaryPrimitives.ReadUInt16BigEndian(bytes[10..]) != 2) return null;
        string? title = null;
        bool eof = false, content = false;
        for (int offset = 0; offset < bytes.Length;)
        {
            if (bytes.Length - offset < 12) return null;
            var chunk = bytes[offset..];
            uint length = BinaryPrimitives.ReadUInt32BigEndian(chunk[4..]);
            if (length < 12 || length > chunk.Length) return null;
            chunk = chunk[..(int)length];
            ushort major = BinaryPrimitives.ReadUInt16BigEndian(chunk[8..]);
            ushort minor = BinaryPrimitives.ReadUInt16BigEndian(chunk[10..]);
            if (!eof)
            {
                if (chunk[..4].SequenceEqual("chdr"u8) && major == 10 && minor == 2 && length == 704)
                    title = ReadTitle(chunk, 144, 256, 0, true);
                else if (!mapVariant && chunk[..4].SequenceEqual("gvar"u8) && major == 10 && minor == 1
                         && game is "halo3" or "halo3odst")
                {
                    content = true;
                    title ??= ReadTitle(chunk, game == "halo3odst" ? 21 : 20, 64, 4, false);
                }
                else if (mapVariant && chunk[..4].SequenceEqual("mvar"u8))
                {
                    content = true;
                    if (major == 12 && minor == 1 && game == "halo3") title ??= ReadTitle(chunk, 20, 64, 0, false);
                }
                else if (!mapVariant && chunk[..4].SequenceEqual("mpvr"u8)) content = true;
            }
            if (chunk[..4].SequenceEqual("_eof"u8)) eof = true;
            offset += (int)length;
        }
        return eof && content ? title : null;
    }

    private static string? ReadTitle(ReadOnlySpan<byte> bytes, int start, int maximumBytes, int shift, bool littleEndian)
    {
        if (start < 0 || start >= bytes.Length) return null;
        var decoded = new List<byte>();
        for (int index = start; index + 1 + (shift > 0 ? 1 : 0) < bytes.Length && index < start + maximumBytes; index += 2)
        {
            byte first = (byte)((bytes[index] << shift) | (shift == 0 ? 0 : bytes[index + 1] >> (8 - shift)));
            byte second = (byte)((bytes[index + 1] << shift) | (shift == 0 ? 0 : bytes[index + 2] >> (8 - shift)));
            if (first == 0 && second == 0)
            {
                try
                {
                    var value = StrictUtf16.GetString(decoded.ToArray()).Trim();
                    return value.Length > 0 && !value.Any(char.IsControl) ? value : null;
                }
                catch (DecoderFallbackException) { return null; }
            }
            decoded.Add(littleEndian ? first : second);
            decoded.Add(littleEndian ? second : first);
        }
        return null; // Do not accept unterminated or truncated strings.
    }

    // Format reference (independently implemented, read only):
    // https://github.com/Lord-Zedd/MCCLocalizationEditor/blob/master/MCCLocalizationEditor/LocalizationData.cs
    internal static Dictionary<uint, string> ReadLocalization(ReadOnlySpan<byte> bytes)
    {
        var result = new Dictionary<uint, string>();
        if (bytes.Length < 128 || BinaryPrimitives.ReadUInt32LittleEndian(bytes) != 0x90ce6b7a) return result;
        uint indexLength = BinaryPrimitives.ReadUInt32LittleEndian(bytes[120..]);
        uint stringLength = BinaryPrimitives.ReadUInt32LittleEndian(bytes[124..]);
        if (indexLength % 4 != 0 || 128L + indexLength + stringLength > bytes.Length) return result;
        int indexEnd = 128 + (int)indexLength, cursor = indexEnd, end = indexEnd + (int)stringLength;
        try
        {
            for (int i = 128; i < indexEnd; i += 4)
            {
                int size = bytes[cursor..end].IndexOf((byte)0);
                if (size < 0) return new();
                result[BinaryPrimitives.ReadUInt32LittleEndian(bytes[i..])] = StrictUtf8.GetString(bytes.Slice(cursor, size));
                cursor += size + 1;
            }
        }
        catch (DecoderFallbackException) { return new(); }
        return result;
    }

    internal static uint HashKey(string key)
    {
        uint hash = 0xffffffff;
        foreach (byte value in Encoding.UTF8.GetBytes(key.ToUpperInvariant()))
        {
            hash ^= (uint)value << 24;
            for (int bit = 0; bit < 8; bit++) hash = (hash << 1) ^ ((hash & 0x80000000) != 0 ? 0x04c11db7u : 0);
        }
        return hash;
    }

    internal static string NormalizeTitle(string title)
    {
        // Preserve mixed-case author choices. Only soften all-capital presentation text.
        if (title.Any(char.IsLower)) return title.Trim();
        return Regex.Replace(title.Trim(), @"[\p{L}\p{N}]+(?:[-'][\p{L}\p{N}]+)*", match =>
            Acronyms.Contains(match.Value) ? match.Value.ToUpperInvariant()
                : CultureInfo.InvariantCulture.TextInfo.ToTitleCase(match.Value.ToLowerInvariant()));
    }

    internal static string FormatIdentifier(string value)
    {
        if (string.IsNullOrWhiteSpace(value)) return "Unknown";
        value = Regex.Replace(value.Trim().TrimStart('$').Replace('_', ' '), "([a-z])([A-Z])", "$1 $2");
        return Regex.Replace(value, @"[\p{L}\p{N}]+(?:[-'][\p{L}\p{N}]+)*", match =>
            Acronyms.Contains(match.Value) ? match.Value.ToUpperInvariant()
                : CultureInfo.InvariantCulture.TextInfo.ToTitleCase(match.Value.ToLowerInvariant()));
    }
}
