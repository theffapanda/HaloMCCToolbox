using System.Buffers.Binary;
using System.Globalization;
using System.IO;

namespace HaloToolbox;

internal sealed record PlaylistSetting(string Label, string Value);

internal sealed record PlaylistMatchSettings(IReadOnlyList<PlaylistSetting> Items, string Status)
{
    public IReadOnlyList<PlaylistSetting> StartingEquipment { get; init; } = [];
    public IReadOnlyList<PlaylistSetting> PlayerTraits { get; init; } = [];
    public bool HasPlayerDetails => StartingEquipment.Count != 0 || PlayerTraits.Count != 0;
    public static PlaylistMatchSettings Unavailable(string reason) => new(
        [new("Time limit", "Unavailable"), new("Score to win", "Unavailable")], reason);
}

/// <summary>Reads settings only; never loads or modifies game code or variant files.</summary>
internal static partial class PlaylistMatchSettingsReader
{
    // Wire-format references (independent, bounded read-only implementation):
    // https://github.com/Blam-Network/blf/tree/main/blf_lib/src/blam
    // https://github.com/KornnerStudios/KSoft.Blam/tree/master/KSoft.Blam
    // https://github.com/pnill/cartographer/blob/development/xlive/Blam/Engine/saved_games/game_variant.h
    // https://github.com/nocti1/HaloCE-Gametype-Editor/blob/main/HaloCE%20Gametype%20Editor/Structs.h
    // https://github.com/Gamergotten/Megalograph/tree/main/XMLs
    internal static PlaylistMatchSettings Read(ReadOnlySpan<byte> bytes, string game)
    {
        try
        {
            if (PlaylistNameResolver.ReadVariantTitle(bytes, game, false) is null)
                return PlaylistMatchSettings.Unavailable("Match settings unavailable: unsupported or malformed variant.");
            if (game == "halo2") return ReadHalo2(bytes);
            if (game == "halo1") return ReadHalo1(bytes);
            for (int offset = 0; offset + 12 <= bytes.Length;)
            {
                var chunk = bytes[offset..];
                int length = checked((int)BinaryPrimitives.ReadUInt32BigEndian(chunk[4..]));
                if (length < 12 || length > chunk.Length) throw new InvalidDataException();
                chunk = chunk[..length];
                int major = BinaryPrimitives.ReadUInt16BigEndian(chunk[8..]);
                int minor = BinaryPrimitives.ReadUInt16BigEndian(chunk[10..]);
                if (chunk[..4].SequenceEqual("gvar"u8) && major == 10 && minor == 1 && game is "halo3" or "halo3odst")
                    return ReadHalo3(chunk[12..], game == "halo3odst");
                if (chunk[..4].SequenceEqual("mpvr"u8) && minor == 1 &&
                    ((game == "haloreach" && major == 54) || (game == "halo4" && major == 132) || (game == "halo2a" && major == 137)))
                {
                    if (chunk.Length < 40) throw new InvalidDataException();
                    int used = checked((int)BinaryPrimitives.ReadUInt32BigEndian(chunk[36..]));
                    if (used <= 0 || used > chunk.Length - 40) throw new InvalidDataException();
                    return ReadMegalo(chunk.Slice(40, used), game);
                }
                if (chunk[..4].SequenceEqual("_eof"u8)) break;
                offset += length;
            }
            return PlaylistMatchSettings.Unavailable("Match settings are not yet decoded for this variant format.");
        }
        catch (Exception ex) when (ex is InvalidDataException or OverflowException or ArgumentOutOfRangeException)
        {
            return PlaylistMatchSettings.Unavailable("Match settings unavailable: unsupported or malformed variant.");
        }
    }

    private static PlaylistMatchSettings ReadHalo1(ReadOnlySpan<byte> bytes)
    {
        int engine = BinaryPrimitives.ReadInt32LittleEndian(bytes[48..]);
        int teams = BinaryPrimitives.ReadInt32LittleEndian(bytes[52..]);
        int score = BinaryPrimitives.ReadInt32LittleEndian(bytes[88..]);
        int ticks = BinaryPrimitives.ReadInt32LittleEndian(bytes[120..]);
        if (engine is < 1 or > 5 || teams is < 0 or > 1 || score < 0 || ticks < 0) throw new InvalidDataException();
        var details = ReadHalo1PlayerDetails(bytes);
        return WithPlayerDetails(new([
            new("Time limit", TickTime(ticks, true)),
            new("Score to win", engine is 3 or 4 ? Time(score, "min") : Limit(score)),
            new("Teams", Toggle(teams == 1)),
            new("Friendly fire", Toggle(BinaryPrimitives.ReadInt32LittleEndian(bytes[108..]) != 0)),
            new("Lives", Limit(BinaryPrimitives.ReadInt32LittleEndian(bytes[80..]))),
            new("Respawn time", TickTime(BinaryPrimitives.ReadInt32LittleEndian(bytes[72..]))),
            new("Suicide penalty", TickTime(BinaryPrimitives.ReadInt32LittleEndian(bytes[76..]))),
            new("Betrayal penalty", TickTime(BinaryPrimitives.ReadInt32LittleEndian(bytes[112..])))
        ], "Match settings read from the game variant."), details);
    }

    private static string TickTime(int ticks, bool unlimited = false) => ticks == 0 && unlimited ? "Unlimited"
        : $"{(ticks / (unlimited ? 1800d : 30d)).ToString("0.##", CultureInfo.InvariantCulture)} {(unlimited ? "min" : "sec")}";

    private static PlaylistMatchSettings ReadHalo2(ReadOnlySpan<byte> bytes)
    {
        int engine = BinaryPrimitives.ReadInt32LittleEndian(bytes[68..]);
        int flags = BinaryPrimitives.ReadInt32LittleEndian(bytes[72..]);
        int round = BinaryPrimitives.ReadInt32LittleEndian(bytes[76..]);
        int score = BinaryPrimitives.ReadInt32LittleEndian(bytes[80..]);
        int seconds = BinaryPrimitives.ReadInt32LittleEndian(bytes[84..]);
        if (engine is < 1 or > 9 || round is < 0 or > 6 || score < 0 || seconds < 0) throw new InvalidDataException();
        var items = new List<PlaylistSetting>
        {
            new("Time limit", seconds == 0 ? "Unlimited" : $"{(seconds / 60d).ToString("0.##", CultureInfo.InvariantCulture)} min"), new("Score to win", Limit(score)),
            new("Rounds", new[] { "1", "2", "4", "6", "First to 2 wins", "First to 3 wins", "First to 4 wins" }[round]),
            new("Teams", Toggle((flags & 1) != 0)), new("Friendly fire", Toggle((flags & 128) != 0)),
            new("Lives per round", Limit(BinaryPrimitives.ReadInt32LittleEndian(bytes[124..]))),
            new("Respawn time", Time(BinaryPrimitives.ReadInt32LittleEndian(bytes[128..]), "sec", false)),
            new("Suicide penalty", Time(BinaryPrimitives.ReadInt32LittleEndian(bytes[132..]), "sec", false)),
            new("Betrayal penalty", Time(BinaryPrimitives.ReadInt32LittleEndian(bytes[172..]), "sec", false))
        };
        return WithPlayerDetails(new(items, "Match settings read from the game variant."), ReadHalo2PlayerDetails(bytes, flags));
    }

    private static PlaylistMatchSettings ReadHalo3(ReadOnlySpan<byte> bytes, bool odst)
    {
        var bits = new Bits(bytes);
        int engine = bits.Read(4);
        if (odst) { if (engine != 11 || bits.Read(8) != 2) throw new InvalidDataException(); }
        else if (engine is < 1 or > 10) throw new InvalidDataException();
        bits.Skip(64);
        bits.String(16, odst ? 16 : 32);
        bits.String(8, 128);
        bits.String(8, 16);
        bits.Skip(5 + 1 + 64 * 3 + 32 * 3 + 4 + 3 + (odst ? 5 : 16) + 64 + 1);
        bool teams = bits.Read(1) != 0;
        bits.Skip(2);
        int minutes = bits.Read(8), rounds = bits.Read(4), wins = bits.Read(4);
        var items = Common(minutes, rounds, wins, teams);
        ReadRespawn(ref bits, items, false, false);
        // Halo 3 player traits occupy 71 bits on the wire.
        bits.Skip(71);
        bits.Skip(3);
        items.Add(new("Friendly fire", Toggle(bits.Read(1) != 0)));
        bits.Skip(4);
        bits.Skip(2);
        var details = new PlayerDetails();
        ReadHalo3PlayerTraits(ref bits, odst, details);
        bits.Skip(16 + 71 * 3 + 21 + 3);
        if (!odst)
        {
            int? score = null;
            switch (engine)
            {
                case 1: bits.Skip(7); score = bits.Read(6); break;
                case 2: score = bits.Signed(10); break;
                case 3: bits.Skip(2); score = bits.Signed(11); break;
                case 4: bits.Skip(1); score = bits.Read(10); break;
                case 6: bits.Skip(3); score = bits.Read(10); break;
                case 7: bits.Skip(3); score = bits.Read(9); break;
                case 9: bits.Skip(9); score = bits.Read(6); break;
            }
            items.Insert(1, new("Score to win", score.HasValue ? Limit(score.Value) : "Not used by this mode"));
        }
        else
        {
            items.RemoveAll(x => x.Label is "Rounds" or "Rounds to win" or "Lives per round" or "Team lives per round");
            items.Insert(1, new("Score to win", "Not used by Firefight"));
        }
        return WithPlayerDetails(new(items, "Match settings read from the game variant."), details);
    }

    private static PlaylistMatchSettings ReadMegalo(ReadOnlySpan<byte> bytes, string game)
    {
        bool reach = game == "haloreach";
        var bits = new Bits(bytes);
        int engine = bits.Read(4);
        bool firefight = reach && engine == 4;
        if (engine != 2 && !firefight) throw new InvalidDataException();
        if (!firefight)
        {
            int version = bits.Read(32);
            if ((reach && version is not (106 or 107)) || (game == "halo4" && version != 259) ||
                (game == "halo2a" && version != 262))
                throw new InvalidDataException();
            bits.Skip(32);
        }
        int fileType = bits.Read(4) - 1;
        if (fileType != 6) throw new InvalidDataException();
        bits.Skip(32 + 64 * 4);
        int activity = bits.Read(reach ? 3 : 2);
        int mode = bits.Read(3), metadataEngine = bits.Read(3);
        if (metadataEngine != engine) throw new InvalidDataException();
        bits.Skip(32 + 8);
        for (int i = 0; i < 2; i++) { bits.Skip(128); bits.String(8, 16); bits.Skip(1); }
        bits.String(16, 128); bits.String(16, 128);
        bits.Skip(8); // Game variant icon.
        if (activity == (reach ? 3 : 2)) bits.Skip(16); // Matchmaking hopper ID.
        if (firefight) bits.Skip(34); // Difficulty and skull flags.
        bits.Skip(reach ? 1 : 2);
        bool teams = bits.Read(1) != 0;
        bits.Skip(3);
        int minutes = bits.Read(8), rounds = bits.Read(5), wins = bits.Read(4);
        var items = Common(minutes, rounds, wins, teams);
        if (reach)
        {
            items.Add(new("Sudden death", Time(bits.Read(7) - 1, "sec", false)));
            items.Add(new("Grace period", Time(bits.Read(5), "sec", false)));
        }
        else
        {
            items.Add(new("Kill cam", Toggle(bits.Read(1) != 0)));
            bits.Skip(2 + 8 + 4 + 16);
        }
        ReadRespawn(ref bits, items, true, !reach);
        var details = new PlayerDetails();
        if (reach)
        {
            try
            {
                ReadReachBaseTail(ref bits, items, details);
                if (firefight)
                {
                    items.RemoveAll(x => x.Label is "Rounds" or "Rounds to win" or "Lives per round" or "Team lives per round");
                    items.Insert(1, new("Score to win", "Not used by Firefight"));
                    bits.Skip(8);
                    items.Add(new("Sets", Limit(bits.Read(8))));
                    bits.Skip(4 + 15 + 15);
                    items.Add(new("Starting team lives", bits.Read(7).ToString(CultureInfo.InvariantCulture)));
                }
                else items.Insert(1, new("Score to win", Limit(ReadReachScore(ref bits))));
                return WithPlayerDetails(new(items, "Match settings read from the game variant."), details);
            }
            catch (InvalidDataException) { /* Keep the independently decoded common rules. */ }
        }
        else
        {
            try
            {
                int score = ReadHalo4Score(ref bits, game == "halo2a", details);
                items.Insert(1, new("Score to win", Limit(score)));
                return WithPlayerDetails(new(items, "Match settings read from the game variant."), details);
            }
            catch (InvalidDataException) { /* Keep the independently decoded common rules. */ }
        }
        items.Insert(1, new("Score to win", "Unavailable"));
        return WithPlayerDetails(new(items, "Match settings read from the game variant. Score to win is unavailable for this format."), details);
    }

    private static void ReachTraits(ref Bits bits)
    {
        bits.Skip(94);
        if (bits.Read(1) != 0) bits.Skip(9);
        bits.Skip(22);
    }

    private static void ReadReachBaseTail(ref Bits bits, List<PlaylistSetting> items, PlayerDetails details)
    {
        ReachTraits(ref bits);
        bits.Skip(3);
        items.Add(new("Friendly fire", Toggle(bits.Read(1) != 0)));
        bits.Skip(4 + 6);
        ReadReachPlayerTraits(ref bits, details);
        bits.Skip(16);
        for (int i = 0; i < 3; i++) ReachTraits(ref bits);
        bits.Skip(21 + 3 + 5);
        for (int i = 0; i < 8; i++)
        {
            bits.Skip(4);
            StringTable(ref bits, 1, 5, 6);
            bits.Skip(4 + 1 + 96 + 5);
        }
        ReadLoadouts(ref bits, "haloreach", details);
    }

    private static int ReadReachScore(ref Bits bits)
    {
        int traits = bits.Read(5);
        if (traits > 16) throw new InvalidDataException();
        for (int i = 0; i < traits; i++) { bits.Skip(14); ReachTraits(ref bits); }
        int options = bits.Read(5);
        if (options > 16) throw new InvalidDataException();
        for (int i = 0; i < options; i++)
        {
            bits.Skip(14);
            if (bits.Read(1) != 0) bits.Skip(40);
            else { bits.Skip(3); int count = bits.Read(4); bits.Skip(count * 24 + 3); }
        }
        StringTable(ref bits, 7, 15, 15);
        bits.Skip(7);
        StringTable(ref bits, 1, 9, 9);
        StringTable(ref bits, 1, 12, 12);
        StringTable(ref bits, 1, 9, 9);
        bits.Skip(10);
        int maps = bits.Read(6);
        bits.Skip(maps * 16 + 1 + 15 * 32 + 1);
        int score = bits.Signed(16);
        if (score < -1) throw new InvalidDataException();
        return score;
    }

    private static void Halo4Traits(ref Bits bits, bool halo2a)
    {
        OptionalTraitValues(ref bits, 13); // Health, shields and damage resistance.
        bits.Skip(10);
        OptionalTraitValues(ref bits, 22); // Weapons, equipment and ordnance modifiers.
        bits.Skip(73);
        OptionalTraitValues(ref bits, 4); // Movement.
        bits.Skip(halo2a ? 16 : 14);
        OptionalTraitValues(ref bits, 1); // Player scale.
        bits.Skip(135 + (halo2a ? 10 : 0)); // Appearance, colors and effects.
        OptionalTraitValues(ref bits, 2); // Sensors.
        bits.Skip(halo2a ? 18 : 17);
    }

    private static void OptionalTraitValues(ref Bits bits, int count)
    {
        for (int i = 0; i < count; i++) if (bits.Read(1) != 0) bits.Skip(16);
    }

    private static int ReadHalo4Score(ref Bits bits, bool halo2a, PlayerDetails details)
    {
        // Score follows variable-length traits, team names, loadouts, ordnance,
        // script options and localized strings. Never use an absolute file offset.
        Halo4Traits(ref bits, halo2a); // Respawn traits.
        bits.Skip(8 + (halo2a ? 5 : 6)); // Social and map options.
        ReadHalo4PlayerTraits(ref bits, halo2a, details);
        bits.Skip(24 + (halo2a ? 55 : 0)); // Map equipment settings.
        for (int i = 0; i < 8; i++)
        {
            Halo4Traits(ref bits, halo2a);
            bits.Skip(halo2a ? 6 : 7); // Powerup duration.
        }
        bits.Skip(64);
        int requisitions = bits.Read(7);
        bits.Skip(requisitions * 305 + 32);
        bits.Skip(5); // Team options.
        for (int i = 0; i < 8; i++)
        {
            bits.Skip(6);
            StringTable(ref bits, 1, 10, 10, 17);
            bits.Skip(4 + 1 + 128 + 5 + 37); // Team colors, fireteams and emblem.
        }
        ReadLoadouts(ref bits, halo2a ? "halo2a" : "halo4", details);
        bits.Skip(5 + 8 + 48); // Ordnance options.
        bits.String(8, 32);
        bits.Skip(32);
        for (int i = 0; i < 3; i++) bits.String(8, 32);
        bits.Skip(1);
        for (int i = 0; i < 32; i++) { bits.String(8, 32); bits.Skip(30); }
        bits.Skip(60);

        int traits = bits.Read(5);
        if (traits > 16) throw new InvalidDataException();
        for (int i = 0; i < traits; i++)
        {
            bits.Skip(16);
            Halo4Traits(ref bits, halo2a);
            bits.Skip(halo2a ? 1 : 2); // Hidden / runtime flags.
        }
        int options = bits.Read(5);
        if (options > 16) throw new InvalidDataException();
        for (int i = 0; i < options; i++)
        {
            bits.Skip(16);
            if (bits.Read(1) != 0) bits.Skip(40);
            else { bits.Skip(4); int count = bits.Read(5); bits.Skip(count * 26 + 4); }
        }
        StringTable(ref bits, 8, 16, 16, 17);
        bits.Skip(8);
        StringTable(ref bits, 1, 11, 11, 17);
        StringTable(ref bits, 1, 13, 13, 17);
        StringTable(ref bits, 1, 13, 13, 17);
        StringTable(ref bits, 1, 10, 10, 17);
        bits.Skip(10);
        int maps = bits.Read(6);
        bits.Skip(maps * 16 + 1 + 15 * 32 + 1);
        return bits.Read(16);
    }

    private static void StringTable(ref Bits bits, int countBits, int offsetBits, int sizeBits, int languages = 12)
    {
        int count = bits.Read(countBits);
        if (count == 0) return;
        int maximumOffset = -1;
        for (int i = 0; i < count * languages; i++)
            if (bits.Read(1) != 0) maximumOffset = Math.Max(maximumOffset, bits.Read(offsetBits));
        int size = bits.Read(sizeBits);
        if (maximumOffset >= size) throw new InvalidDataException();
        if (bits.Read(1) != 0) size = bits.Read(sizeBits);
        bits.Skip(size * 8);
    }

    private static List<PlaylistSetting> Common(int minutes, int rounds, int wins, bool teams) =>
    [
        new("Time limit", Time(minutes, "min")),
        new("Rounds", Limit(rounds)),
        new("Rounds to win", wins == 0 ? "Disabled" : wins.ToString(CultureInfo.InvariantCulture)),
        new("Teams", Toggle(teams))
    ];

    private static void ReadRespawn(ref Bits bits, List<PlaylistSetting> items, bool megalo, bool halo4)
    {
        bits.Skip(halo4 ? 5 : 4);
        items.Add(new("Lives per round", Limit(bits.Read(6))));
        items.Add(new("Team lives per round", Limit(bits.Read(7))));
        if (halo4) bits.Skip(8);
        items.Add(new("Respawn time", Time(bits.Read(8), "sec", false)));
        items.Add(new("Suicide penalty", Time(bits.Read(8), "sec", false)));
        items.Add(new("Betrayal penalty", Time(bits.Read(8), "sec", false)));
        bits.Skip(4 + (megalo ? 4 : 0) + 6);
    }

    private static string Toggle(bool value) => value ? "Enabled" : "Disabled";
    private static string Limit(int value) => value <= 0 ? "Unlimited" : value.ToString(CultureInfo.InvariantCulture);
    private static string Time(int value, string unit, bool unlimited = true) => value < 0 || (value == 0 && unlimited)
        ? "Unlimited" : $"{value.ToString(CultureInfo.InvariantCulture)} {unit}";

    private ref struct Bits(ReadOnlySpan<byte> data)
    {
        private readonly ReadOnlySpan<byte> _data = data;
        private int _position;
        public int Read(int count)
        {
            if (count is < 0 or > 32 || count > _data.Length * 8 - _position) throw new InvalidDataException();
            uint value = 0;
            for (int i = 0; i < count; i++, _position++) value = (value << 1) | (uint)((_data[_position / 8] >> (7 - _position % 8)) & 1);
            return unchecked((int)value);
        }
        public int Signed(int count) { int value = Read(count); return (value << (32 - count)) >> (32 - count); }
        public void Skip(int count)
        {
            if (count < 0 || count > _data.Length * 8 - _position) throw new InvalidDataException();
            _position += count;
        }
        public void String(int width, int maximum)
        {
            for (int i = 0; i < maximum; i++) if (Read(width) == 0) return;
            throw new InvalidDataException();
        }
    }
}
