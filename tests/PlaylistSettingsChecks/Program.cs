using HaloToolbox;
using System.Buffers.Binary;
using System.Text;
using System.Xml.Linq;

int checks = 0;
void Check(bool condition, string message)
{
    if (!condition) throw new Exception(message);
    checks++;
}
string Value(PlaylistMatchSettings settings, string label) => settings.Items.Single(x => x.Label == label).Value;
string Equipment(PlaylistMatchSettings settings, string label) => settings.StartingEquipment.Single(x => x.Label == label).Value;
string Trait(PlaylistMatchSettings settings, string label) => settings.PlayerTraits.Single(x => x.Label == label).Value;

// Fixed-layout fixtures test units and sentinel values without relying on names or installed files.
var halo2 = new byte[1312];
Encoding.Unicode.GetBytes("Misleading 50 kills 12 min\0").CopyTo(halo2, 4);
BinaryPrimitives.WriteInt32LittleEndian(halo2.AsSpan(68), 2);
BinaryPrimitives.WriteInt32LittleEndian(halo2.AsSpan(80), 37);
BinaryPrimitives.WriteInt32LittleEndian(halo2.AsSpan(84), 510);
var settings = PlaylistMatchSettingsReader.Read(halo2, "halo2");
Check(Value(settings, "Score to win") == "37", "Read score from data, not the title");
Check(Value(settings, "Time limit") == "8.5 min", "Convert Halo 2 seconds to minutes without truncating");
halo2[214] = 3; halo2[215] = 5;
settings = PlaylistMatchSettingsReader.Read(halo2, "halo2");
Check(Equipment(settings, "Primary weapon") == "Battle Rifle" && Equipment(settings, "Secondary weapon") == "SMG", "Halo 2 byte-sized weapon selectors");
Array.Clear(halo2, 80, 8);
settings = PlaylistMatchSettingsReader.Read(halo2, "halo2");
Check(Value(settings, "Time limit") == "Unlimited" && Value(settings, "Score to win") == "Unlimited", "Zero means unlimited");
Check(Value(settings, "Respawn time") == "0 sec", "Zero respawn does not mean unlimited");
var ce = new byte[1160];
Encoding.Unicode.GetBytes("Test\0").CopyTo(ce, 0);
BinaryPrimitives.WriteInt32LittleEndian(ce.AsSpan(48), 3);
BinaryPrimitives.WriteInt32LittleEndian(ce.AsSpan(88), 2);
BinaryPrimitives.WriteInt32LittleEndian(ce.AsSpan(120), 21600);
settings = PlaylistMatchSettingsReader.Read(ce, "halo1");
Check(Value(settings, "Score to win") == "2 min" && Value(settings, "Time limit") == "12 min", "CE timed score and tick time have different units");
ce[94] = 20; ce[95] = 4;
BinaryPrimitives.WriteSingleLittleEndian(ce.AsSpan(84), 1.5f);
settings = PlaylistMatchSettingsReader.Read(ce, "halo1");
Check(Equipment(settings, "Primary weapon") == "Assault Rifle" && Equipment(settings, "Secondary weapon") == "Pistol", "MCC CE starting weapons occupy the high weapon-set bytes");
Check(Trait(settings, "Health") == "150%", "CE health multiplier");
foreach (var (game, primary, secondary, expectedPrimary, expectedSecondary) in new[]
{
    ("haloreach", 0, 1, "DMR", "Assault Rifle"),
    ("halo4", 43, 1, "Battle Rifle", "Assault Rifle"),
    ("halo2a", 16, 14, "Battle Rifle", "SMG")
})
{
    foreach (int speed in new[] { 32767, 32947, 33013 })
    {
        var fixture = Fixtures.Megalo(game, primary, secondary, speed);
        var decoded = PlaylistMatchSettingsReader.Read(fixture, game);
        Check(Value(decoded, "Score to win") == "37", $"Variable traits preserve score alignment for {game}");
        Check(Equipment(decoded, "Primary weapon") == expectedPrimary && Equipment(decoded, "Secondary weapon") == expectedSecondary, $"{game} weapon selections are decoded from data");
        Check(Equipment(decoded, "Loadout 1") == $"{expectedPrimary} / {expectedSecondary}", $"{game} preset weapon pairs");
        Check(Trait(decoded, "Shields") == "0%", $"{game} explicit zero differs from default");
        Check(Trait(decoded, "Infinite ammo") == "Bottomless clip", $"{game} ammo enum");
        Check(Trait(decoded, "Motion tracker") == "Disabled", $"{game} radar enum");
        string expectedSpeed = game == "haloreach" ? "120%" : speed == 32767 ? "0%" : speed == 32947 ? "110%" : "150%";
        Check(Trait(decoded, "Player speed") == expectedSpeed, $"{game} speed unit conversion");
        if (game == "haloreach") Check(Trait(decoded, "Jump height") == "125%", "Reach optional jump override");
    }
    var sentinel = PlaylistMatchSettingsReader.Read(Fixtures.Megalo(game, 252, 255), game);
    Check(Equipment(sentinel, "Primary weapon") == "Random" && Equipment(sentinel, "Secondary weapon") == "None", $"{game} random/none are not weapon IDs");
    var unknown = PlaylistMatchSettingsReader.Read(Fixtures.Megalo(game, 200, 253), game);
    Check(Equipment(unknown, "Primary weapon") == "Unknown weapon (200)" && Equipment(unknown, "Secondary weapon") == "Default / loadout", $"{game} unknown and inherited weapons stay explicit");
}
var random = new Random(42);
for (int size = 0; size < 1500; size += 13)
{
    var junk = new byte[size]; random.NextBytes(junk);
    foreach (var game in new[] { "halo1", "halo2", "halo3", "halo3odst", "haloreach", "halo4", "halo2a", "unknown" })
        Check(Value(PlaylistMatchSettingsReader.Read(junk, game), "Time limit") == "Unavailable", "Reject random and truncated input");
}
if (args.Length == 0) { Console.WriteLine($"PASS: {checks} checks (installation audit not requested)."); return; }
string root = args[0];
var names = new PlaylistNameResolver(root);
var entries = XDocument.Load(Path.Combine(root, "data", "careerdb", "findgamehopperdb-v4.xml"))
    .Descendants("Playlist").Where(p => (string?)p.Attribute("isDebug") != "true")
    .Elements("HopperEntry").Select(e => (Game: PlaylistNameResolver.InferGame((string?)e.Attribute("map") ?? "", (string?)e.Attribute("game_variant") ?? ""), Id: (string?)e.Attribute("game_variant") ?? ""))
    .Distinct().ToArray();
foreach (var group in entries.GroupBy(e => e.Game))
{
    var results = group.Select(e => (e.Id, Settings: names.ResolveVariant(e.Game, e.Id, false).MatchSettings)).ToArray();
    Console.WriteLine($"{group.Key}: {results.Count(x => x.Settings.Items[0].Value != "Unavailable")}/{results.Length} decoded");
    foreach (var result in results)
    {
        Check(Value(result.Settings, "Time limit") != "Unavailable", $"Time limit unavailable: {result.Id}");
        Check(result.Settings.Items.Select(x => x.Label).Distinct().Count() == result.Settings.Items.Count, $"Duplicate labels: {result.Id}");
        Check(Value(result.Settings, "Score to win") != "Unavailable", $"Unexpected score fallback: {result.Id}");
        Check(result.Settings.StartingEquipment.Count >= 2 && result.Settings.PlayerTraits.Count >= 5, $"Player settings unavailable: {result.Id}");
        Check(result.Settings.PlayerTraits.Select(x => x.Label).Distinct().Count() == result.Settings.PlayerTraits.Count, $"Duplicate trait labels: {result.Id}");
    }
}
foreach (var (game, id, minutes, score) in new[]
{
    ("halo2a", "H2A_Gungoose_CTF", "10 min", "3"),
    ("halo4", "H4_SLAY_LEG_BR_DUBS_132", "12 min", "30"),
    ("halo3", "dodgeball_010", "2 min", "100"),
    ("haloreach", "hr_2v2_team_multiFlag_dmr_ar_3points_tu", "12 min", "3"),
    ("halo1", "h1_2v2_team_slayer_50kills_12min", "12 min", "50"),
    ("halo2", "H2_4v4_Multi_Flag_CTF_3_BR", "12 min", "3")
})
{
    var name = names.ResolveVariant(game, id, false);
    Check(Value(name.MatchSettings, "Time limit") == minutes && Value(name.MatchSettings, "Score to win") == score, $"Installed fixture: {id}");
    Check(ReferenceEquals(name.MatchSettings, names.ResolveVariant(game, id, false).MatchSettings), "Cache settings per reload");
    var bytes = File.ReadAllBytes(Path.Combine(root, PlaylistNameResolver.ContentDirectory(game)!, "hopper_game_variants", id + ".bin"));
    foreach (int length in new[] { 0, 1, 12, 47, 128, 139, 751, 791, 900 })
        if (length < bytes.Length) Check(Value(PlaylistMatchSettingsReader.Read(bytes.AsSpan(0, length), game), "Time limit") == "Unavailable", "Reject incomplete variant");
    if (game is "halo3" or "haloreach" or "halo2a" or "halo4")
    {
        int chunk = game == "halo3" ? 128 : 752;
        BinaryPrimitives.WriteUInt16BigEndian(bytes.AsSpan(chunk + 8), 999);
        Check(Value(PlaylistMatchSettingsReader.Read(bytes, game), "Time limit") == "Unavailable", "Reject unsupported chunk version");
    }
}
Check(Value(names.ResolveVariant("halo3", "dodgeball_010", false).MatchSettings, "Lives per round") == "1", "Dodgeball elimination lives");
foreach (var (game, id, primary, secondary, label, expected) in new[]
{
    ("halo3", "dodgeball_010", "Plasma Pistol", "Default", "Gravity", "200%"),
    ("halo2a", "H2A_SWAT_c", "Battle Rifle", "Magnum", "Shields", "0%"),
    ("halo4", "h4_4v4_team_shottySnipers_50points", "Sniper Rifle", "Shotgun", "Player speed", "110%"),
    ("haloreach", "hr_2v2_team_multiFlag_dmr_ar_3points_tu", "DMR", "Assault Rifle", "Gravity", "Default")
})
{
    var result = names.ResolveVariant(game, id, false).MatchSettings;
    Check(Equipment(result, "Primary weapon") == primary && Equipment(result, "Secondary weapon") == secondary, $"Installed starting weapons: {id}");
    Check(Trait(result, label) == expected, $"Installed trait: {id} {label}");
}
Check(Equipment(names.ResolveVariant("halo4", "H4_SLAY_LEG_BR_DUBS_132", false).MatchSettings, "Loadout 1") == "Battle Rifle / Assault Rifle", "Halo 4 preset loadout display");

// These bit positions were independently located with the public XML format
// definitions and verified by decompressing the preceding localized string tables.
foreach (var (game, id, scorePosition) in new[]
{
    ("halo2a", "H2A_Gungoose_CTF", 100942),
    ("halo4", "H4_SLAY_LEG_BR_DUBS_132", 122340)
})
{
    var bytes = File.ReadAllBytes(Path.Combine(root, PlaylistNameResolver.ContentDirectory(game)!, "hopper_game_variants", id + ".bin"));
    foreach (int score in new[] { 137, 0, 1000, 3 })
    {
        for (int i = 0; i < 16; i++)
        {
            int pos = 792 * 8 + scorePosition + i, mask = 1 << (7 - pos % 8);
            bytes[pos / 8] = (byte)((bytes[pos / 8] & ~mask) | (((score >> (15 - i)) & 1) != 0 ? mask : 0));
        }
        Check(Value(PlaylistMatchSettingsReader.Read(bytes, game), "Score to win") == (score == 0 ? "Unlimited" : score.ToString()), $"Read changed score from {game} payload");
    }
    // A valid outer chunk with a shortened used payload must preserve common
    // settings but never expose a score from padding or a partial score field.
    foreach (int used in new[] { 400, scorePosition / 8, (scorePosition + 8) / 8 })
    {
        BinaryPrimitives.WriteUInt32BigEndian(bytes.AsSpan(788), (uint)used);
        var partial = PlaylistMatchSettingsReader.Read(bytes, game);
        Check(Value(partial, "Time limit") != "Unavailable", "Preserve common settings on incomplete tail");
        Check(Value(partial, "Score to win") == "Unavailable", "Reject partial score payload");
    }
}
foreach (var game in new[] { "halo4", "halo2a" })
{
    int count = 0;
    foreach (var path in Directory.EnumerateFiles(Path.Combine(root, PlaylistNameResolver.ContentDirectory(game)!, "hopper_game_variants"), "*.bin"))
    {
        if (Path.GetFileName(path) == "H4_BASIC_EDITING_132.bin") continue; // Forge, not a match variant.
        Check(Value(PlaylistMatchSettingsReader.Read(File.ReadAllBytes(path), game), "Score to win") != "Unavailable", $"Decode full installed collection: {path}");
        count++;
    }
    Console.WriteLine($"{game}: {count} installed match variants have score to win");
}
Console.WriteLine($"PASS: {checks} checks; audited {entries.Length} unique live variants.");
if (args.Length > 1)
    File.WriteAllText(args[1], System.Text.Json.JsonSerializer.Serialize(entries.Select(e => new { e.Game, e.Id, Settings = names.ResolveVariant(e.Game, e.Id, false).MatchSettings }), new System.Text.Json.JsonSerializerOptions { WriteIndented = true }));
