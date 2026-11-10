using System.Buffers.Binary;
using System.Diagnostics;
using System.Text;
using System.Xml.Linq;
using HaloToolbox;

int checks = 0;
void Check(bool passed, string message)
{
    if (!passed) throw new Exception(message);
    checks++;
}

Check(PlaylistNameResolver.HashKey("H1_MPMap_1-10_Title") == 0xe7a6b5dc, "Localization key hash");
Check(PlaylistNameResolver.NormalizeTitle("GUNGOOSE CTF") == "Gungoose CTF", "Preserve acronyms");
Check(PlaylistNameResolver.NormalizeTitle("CHIRON TL-34") == "Chiron TL-34", "Preserve map acronym");
Check(PlaylistNameResolver.NormalizeTitle("petetheduck's Arena") == "petetheduck's Arena", "Preserve authored mixed casing");
Check(PlaylistNameResolver.InferGame("", "H2A_Gungoose_CTF") == "halo2a", "Variant-prefix game inference");
Check(PlaylistNameResolver.InferGame("_map_id_halo3odst_mombasa_streets", "h3_fake") == "halo3odst", "Map game takes precedence");

byte[] header = new byte[128];
BinaryPrimitives.WriteUInt32LittleEndian(header, 0x90ce6b7a);
BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(120), uint.MaxValue);
Check(PlaylistNameResolver.ReadLocalization(header).Count == 0, "Reject overflowed localization index");
byte[] locale = new byte[128 + 4 + 4];
header.AsSpan(0, 4).CopyTo(locale);
BinaryPrimitives.WriteUInt32LittleEndian(locale.AsSpan(120), 4);
BinaryPrimitives.WriteUInt32LittleEndian(locale.AsSpan(124), 4);
BinaryPrimitives.WriteUInt32LittleEndian(locale.AsSpan(128), 42);
Encoding.UTF8.GetBytes("Map\0").CopyTo(locale, 132);
Check(PlaylistNameResolver.ReadLocalization(locale)[42] == "Map", "Decode localization record");
locale[^1] = 65;
Check(PlaylistNameResolver.ReadLocalization(locale).Count == 0, "Reject unterminated localization string");

byte[] ce = new byte[1160];
Encoding.Unicode.GetBytes("Élite Arena\0").CopyTo(ce, 0);
Check(PlaylistNameResolver.ReadVariantTitle(ce, "halo1", false) == "Élite Arena", "Unicode title");
Check(PlaylistNameResolver.ReadVariantTitle(ce, "halo1", true) is null, "Do not mistake fixed game metadata for map metadata");
Check(PlaylistNameResolver.ReadVariantTitle(ce[..30], "halo1", false) is null, "Reject truncated fixed format");
Array.Fill(ce, (byte)65, 0, 48);
Check(PlaylistNameResolver.ReadVariantTitle(ce, "halo1", false) is null, "Reject unterminated title");

// Random/truncated inputs must not crash a parser or turn into a plausible title.
var random = new Random(42);
for (int length = 0; length < 1100; length++)
{
    var junk = new byte[length]; random.NextBytes(junk);
    Check(PlaylistNameResolver.ReadVariantTitle(junk, "halo3", false) is null, "Malformed BLF accepted");
    Check(PlaylistNameResolver.ReadLocalization(junk).Count == 0, "Malformed localization accepted");
}

string temporary = Path.Combine(Path.GetTempPath(), "PlaylistNameChecks-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(Path.Combine(temporary, "halo1", "hopper_game_variants"));
try
{
    var first = new PlaylistNameResolver(temporary);
    Check(!first.ResolveVariant("halo1", "absent", false).IsResolved, "Missing file fallback");
    Check(!first.ResolveVariant("halo1", "../outside", false).IsResolved, "Reject path traversal");
    Check(first.ResolveVariant("halo1", "", true).DisplayName == "No map variant specified", "Unspecified variant");
    Check(first.ResolveMap("halo3odst", "_map_id_halo3odst_mombasa_streets", "7").DisplayName.Contains("insertion 7"), "Fallback retains arena distinction");
    Array.Clear(ce); Encoding.Unicode.GetBytes("NEW NAME\0").CopyTo(ce, 0);
    File.WriteAllBytes(Path.Combine(temporary, "halo1", "hopper_game_variants", "absent.bin"), ce);
    Check(!first.ResolveVariant("halo1", "absent", false).IsResolved, "One reload is a stable cache snapshot");
    Check(new PlaylistNameResolver(temporary).ResolveVariant("halo1", "absent", false).DisplayName == "New Name", "Reload invalidates negative cache");
}
finally { Directory.Delete(temporary, true); }

if (args.Length > 0)
{
    var stopwatch = Stopwatch.StartNew();
    string root = args[0];
    var names = new PlaylistNameResolver(root);
    var document = XDocument.Load(Path.Combine(root, "data", "careerdb", "findgamehopperdb-v4.xml"));
    var failures = new List<string>();
    int knownInsertionFallbacks = 0;
    int total = 0, live = 0, maps = 0;
    foreach (var playlist in document.Descendants("Playlist"))
    foreach (var entry in playlist.Elements("HopperEntry"))
    {
        string mapId = (string?)entry.Attribute("map") ?? "", gameId = (string?)entry.Attribute("game_variant") ?? "";
        string mapVariant = (string?)entry.Attribute("map_variant") ?? "", insertion = (string?)entry.Attribute("insertionPoint") ?? "";
        string game = PlaylistNameResolver.InferGame(mapId, gameId);
        total++;
        if ((string?)playlist.Attribute("isDebug") != "true") live++;
        foreach (var (kind, result) in new[] { ("game", names.ResolveVariant(game, gameId, false)), ("base map", names.ResolveMap(game, mapId, insertion)) })
            if (!result.IsResolved)
            {
                // The shipped hopper references insertion 6, while careerdb lists only
                // insertion 5 for this map. A labeled fallback is the correct outcome.
                if (kind == "base map" && mapId == "_map_id_halo3odst_kizingo_boulevard" && insertion == "6") knownInsertionFallbacks++;
                else failures.Add($"{(string?)playlist.Attribute("id")} {kind}: {mapId}/{gameId}: {result.Source}");
            }
        if (!string.IsNullOrWhiteSpace(mapVariant))
        {
            maps++;
            var result = names.ResolveVariant(game, mapVariant, true);
            if (!result.IsResolved) failures.Add($"map variant {mapVariant}: {result.Source}");
        }
    }
    Console.WriteLine($"Audit: {total} entries ({live} non-debug), {maps} specified map variants, {stopwatch.ElapsedMilliseconds} ms.");
    Console.WriteLine($"Explicit fallbacks for absent careerdb insertion-point mappings: {knownInsertionFallbacks}.");
    foreach (var failure in failures.Distinct().Take(40)) Console.WriteLine(failure);
    Check(failures.Count == 0, $"{failures.Count} unresolved names in installed playlists");
    Check(names.ResolveVariant("halo3", "dodgeball_010", false).DisplayName == "Dodgeball", "Dodgeball game title");
    Check(names.ResolveVariant("halo3", "dodgeball_foundry_012", true).DisplayName == "Front Line", "Authored map title");
    Check(names.ResolveVariant("halo4", "paintball", true).DisplayName == "Speedball Arena", "Paintball map title");
    Check(names.ResolveMap("halo1", "_map_id_halo1_chiron", "").DisplayName == "Chiron TL-34", "Localized base map title");
    Check(names.ResolveMap("halo2a", "_map_id_groundhog_forge_skybox01", "").DisplayName == "Skyward", "Correct Skyward mapping");
    Check(names.ResolveMap("halo2a", "_map_id_groundhog_forge_skybox03", "").DisplayName == "Awash", "Correct Awash mapping");
    Check(names.ResolveMap("halo3odst", "_map_id_halo3odst_mombasa_streets", "7").DisplayName == "Crater (Night)", "ODST Crater arena");
    Check(names.ResolveMap("halo3odst", "_map_id_halo3odst_mombasa_streets", "8").DisplayName == "Rally (Night)", "ODST Rally arena");
    Check(names.ResolveVariant("halo3odst", "odst_ff_scoreattack_1round", false).DisplayName == "Score Attack", "ODST bit-packed title");
    var original = File.ReadAllBytes(Path.Combine(root, "halo3", "hopper_game_variants", "dodgeball_010.bin"));
    for (int length = 0; length < original.Length; length++)
    {
        // A complete BLF through _eof is valid even without optional signature chunks.
        if (length == 379) continue;
        Check(PlaylistNameResolver.ReadVariantTitle(original.AsSpan(0, length), "halo3", false) is null, "Reject truncated BLF at " + length);
    }
    var badLength = original.ToArray();
    BinaryPrimitives.WriteUInt32BigEndian(badLength.AsSpan(132), uint.MaxValue);
    Check(PlaylistNameResolver.ReadVariantTitle(badLength, "halo3", false) is null, "Reject oversized chunk");
    var badVersion = original.ToArray();
    BinaryPrimitives.WriteUInt16BigEndian(badVersion.AsSpan(136), 99);
    Check(PlaylistNameResolver.ReadVariantTitle(badVersion, "halo3", false) is null, "Reject unknown variant version");
}
Console.WriteLine($"PASS: {checks} checks.");
