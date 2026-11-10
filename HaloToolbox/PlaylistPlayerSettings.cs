using System.Buffers.Binary;
using System.Globalization;

namespace HaloToolbox;

internal static partial class PlaylistMatchSettingsReader
{
    // These are the variant's base traits. Respawn, objective, powerup and script
    // traits can override them at runtime; do not merge those into the base values.
    private sealed class PlayerDetails
    {
        public List<PlaylistSetting> Equipment { get; } = [];
        public List<PlaylistSetting> Traits { get; } = [];
    }

    private static PlaylistMatchSettings WithPlayerDetails(PlaylistMatchSettings settings, PlayerDetails details) =>
        settings with { StartingEquipment = details.Equipment.ToArray(), PlayerTraits = details.Traits.ToArray() };

    private static string Choice(int value, params string[] values) => (uint)value < values.Length
        ? values[value] : $"Unknown ({value.ToString(CultureInfo.InvariantCulture)})";
    private static string TraitToggle(int value) => Choice(value, "Default", "Disabled", "Enabled");
    private static string Percentage(int value, params int[] percentages) => value == 0 ? "Default"
        : (uint)(value - 1) < percentages.Length ? $"{percentages[value - 1]}%" : $"Unknown ({value})";
    private static string Resistance(int value) => value == 12 ? "Invulnerable"
        : Percentage(value, 10, 50, 90, 100, 110, 150, 200, 300, 500, 1000, 2000);
    private static string Damage(int value) => value == 12 ? "Instant kill"
        : Percentage(value, 0, 25, 50, 75, 90, 100, 110, 125, 150, 200, 300);
    private static string Radar(int value) => Choice(value, "Default", "Disabled", "Allies only", "Normal", "Enhanced");
    private static string RadarRange(int value) => Choice(value, "Default", "10 m", "15 m", "25 m", "50 m", "75 m", "100 m", "150 m");
    private static string Ammo(int value) => Choice(value, "Default", "Disabled", "Enabled", "Bottomless clip");

    private static PlayerDetails ReadHalo1PlayerDetails(ReadOnlySpan<byte> bytes)
    {
        var details = new PlayerDetails();
        int flags = BinaryPrimitives.ReadInt32LittleEndian(bytes[56..]);
        // MCC packs the weapon set into 16 bits and adds two starting-weapon
        // selectors in the remaining bytes of the original CE weapon-set field.
        details.Equipment.Add(new("Primary weapon", Halo1Weapon(bytes[94])));
        details.Equipment.Add(new("Secondary weapon", Halo1Weapon(bytes[95])));
        if (bytes[94] == 0 && bytes[95] == 0)
            details.Equipment.Add(new("Starting equipment", (flags & 32) != 0 ? "Generic (map-defined)" : "Custom (map-defined)"));
        float health = BinaryPrimitives.ReadSingleLittleEndian(bytes[84..]);
        details.Traits.Add(new("Health", float.IsFinite(health) && health >= 0 ? $"{(health * 100).ToString("0.##", CultureInfo.InvariantCulture)}%" : "Unavailable"));
        details.Traits.Add(new("Shields", Toggle((flags & 8) == 0)));
        details.Traits.Add(new("Active camouflage", Toggle((flags & 16) != 0)));
        details.Traits.Add(new("Infinite grenades", Toggle((flags & 4) != 0)));
        details.Traits.Add(new("Motion tracker", (flags & 64) != 0 ? "Allies only" : Toggle((flags & 1) != 0)));
        return details;
    }

    private static PlayerDetails ReadHalo2PlayerDetails(ReadOnlySpan<byte> bytes, int flags)
    {
        var details = new PlayerDetails();
        details.Equipment.Add(new("Primary weapon", Halo2Weapon(bytes[214])));
        details.Equipment.Add(new("Secondary weapon", Halo2Weapon(bytes[215])));
        details.Equipment.Add(new("Starting grenades", Toggle((flags & 2048) != 0)));
        details.Traits.Add(new("Shields", Choice(BinaryPrimitives.ReadInt32LittleEndian(bytes[136..]), "Normal", "Disabled", "Overshields")));
        details.Traits.Add(new("Damage resistance", (flags & 8192) != 0 ? "Increased" : "Normal"));
        details.Traits.Add(new("Weapon damage", (flags & 4096) != 0 ? "Increased" : "Normal"));
        details.Traits.Add(new("Active camouflage", Toggle((flags & 4) != 0)));
        details.Traits.Add(new("Motion tracker", Toggle((flags & 2) != 0)));
        return details;
    }

    private static string Halo2Weapon(int id) => Choice(id, "Map default", "None", "Random", "Battle Rifle", "Magnum",
        "SMG", "Plasma Pistol", "Plasma Rifle", "Rocket Launcher", "Shotgun", "Sniper Rifle", "Brute Shot",
        "Needler", "Covenant Carbine", "Beam Rifle", "Sentinel Beam", "Fuel Rod Gun", "Energy Sword", "Brute Plasma Rifle");

    private static string Halo1Weapon(int id) => id switch
    {
        0 => "Map default", 1 => "None", 2 => "Random", 4 => "Pistol", 6 => "Plasma Pistol", 7 => "Plasma Rifle",
        8 => "Rocket Launcher", 9 => "Shotgun", 10 => "Sniper Rifle", 12 => "Needler", 16 => "Fuel Rod Gun",
        20 => "Assault Rifle", 21 => "Flamethrower", _ => $"Unknown weapon ({id})"
    };

    private static void ReadHalo3PlayerTraits(ref Bits bits, bool odst, PlayerDetails details)
    {
        // Decode into a temporary collection so a truncated block cannot publish partial traits.
        var traits = new List<PlaylistSetting>();
        traits.Add(new("Damage resistance", Resistance(bits.Read(4))));
        traits.Add(new("Shield recharge", Percentage(bits.Read(4), -25, -10, -5, 0, 50, 90, 100, 110, 200)));
        traits.Add(new("Vampirism", Percentage(bits.Read(3), 0, 10, 25, 50, 100)));
        traits.Add(new("Headshot immunity", Choice(bits.Read(2), "Default", "Enabled", "Disabled")));
        traits.Add(new("Shields", Percentage(bits.Read(3), 0, 100, 200, 300, 400)));
        traits.Add(new("Weapon damage", Damage(bits.Read(4))));
        string game = odst ? "halo3odst" : "halo3";
        int primary = bits.Read(8), secondary = bits.Read(8), grenades = bits.Read(2);
        traits.Add(new("Infinite ammo", Ammo(bits.Read(2))));
        traits.Add(new("Recharging grenades", Choice(bits.Read(2), "Default", "Enabled", "Disabled")));
        traits.Add(new("Weapon pickup", Choice(bits.Read(2), "Default", "Enabled", "Disabled")));
        traits.Add(new("Player speed", Percentage(bits.Read(4), 25, 50, 75, 90, 100, 110, 125, 150, 200, 300)));
        traits.Add(new("Gravity", Percentage(bits.Read(3), 50, 75, 100, 150, 200)));
        traits.Add(new("Vehicle use", Choice(bits.Read(2), "Default", "None", "Passenger only", "Full use")));
        traits.Add(new("Active camouflage", Choice(bits.Read(3), "Default", "Disabled", "Poor", "Good", "Invisible")));
        bits.Skip(2 + 3 + 4); // Waypoints, aura and forced color.
        traits.Add(new("Motion tracker", Radar(bits.Read(3))));
        traits.Add(new("Radar range", RadarRange(bits.Read(3))));
        AddWeapons(details, game, primary, secondary);
        details.Equipment.Add(new("Starting grenades", Choice(grenades, "Default", "Map default", "None", "1")));
        details.Traits.AddRange(traits);
    }

    private static void ReadReachPlayerTraits(ref Bits bits, PlayerDetails details)
    {
        var traits = new List<PlaylistSetting>();
        traits.Add(new("Damage resistance", Resistance(bits.Read(4))));
        traits.Add(new("Health", Percentage(bits.Read(3), 0, 100, 150, 200, 300, 400)));
        traits.Add(new("Health recharge", ReachRecharge(bits.Read(4))));
        traits.Add(new("Shields", Percentage(bits.Read(3), 0, 100, 150, 200, 300, 400)));
        traits.Add(new("Shield recharge", ReachRecharge(bits.Read(4))));
        bits.Skip(4); // Overshield recharge.
        traits.Add(new("Headshot immunity", TraitToggle(bits.Read(2))));
        traits.Add(new("Vampirism", Percentage(bits.Read(3), 0, 10, 25, 50, 100)));
        traits.Add(new("Assassination immunity", TraitToggle(bits.Read(2))));
        traits.Add(new("Invulnerable", TraitToggle(bits.Read(2))));
        traits.Add(new("Weapon damage", Damage(bits.Read(4))));
        traits.Add(new("Melee damage", Damage(bits.Read(4))));
        int primary = bits.Read(8), secondary = bits.Read(8), grenades = bits.Read(4);
        traits.Add(new("Infinite ammo", Ammo(bits.Read(2))));
        traits.Add(new("Recharging grenades", TraitToggle(bits.Read(2))));
        traits.Add(new("Weapon pickup", TraitToggle(bits.Read(2))));
        bits.Skip(2 + 2 + 2 + 8); // Armor ability options and selection.
        traits.Add(new("Player speed", Percentage(bits.Read(5), 0, 25, 50, 75, 90, 100, 110, 120, 130, 140, 150, 160, 170, 180, 190, 200, 300)));
        traits.Add(new("Gravity", Percentage(bits.Read(4), 50, 75, 100, 110, 120, 130, 140, 150, 160, 170, 180, 190, 200)));
        bits.Skip(4 + 2); // Vehicle use and double jump.
        traits.Add(new("Jump height", bits.Read(1) != 0 ? $"{bits.Read(9)}%" : "Default"));
        traits.Add(new("Active camouflage", Choice(bits.Read(3), "Default", "Disabled", "Poor", "Good", "Excellent", "Invisible")));
        bits.Skip(2 + 2 + 3 + 4);
        traits.Add(new("Motion tracker", Radar(bits.Read(3))));
        traits.Add(new("Radar range", RadarRange(bits.Read(3))));
        bits.Skip(2);
        AddWeapons(details, "haloreach", primary, secondary);
        details.Equipment.Add(new("Starting grenades", ReachGrenades(grenades)));
        details.Traits.AddRange(traits);
    }

    private static string ReachRecharge(int value) => Percentage(value, -25, -10, -5, 0, 10, 25, 50, 75, 90, 100, 110, 125, 150, 200);
    private static string ReachGrenades(int value) => Choice(value, "Default", "Map default", "None", "1 frag", "2 frag", "3 frag", "4 frag",
        "1 plasma", "2 plasma", "3 plasma", "4 plasma", "1 of each", "2 of each", "3 of each", "4 of each");

    private static double? TraitFloat(ref Bits bits)
    {
        if (bits.Read(1) == 0) return null;
        int raw = bits.Read(16);
        // Signed quantized real: [-200, 200], exact endpoints and midpoint.
        if (raw == 65535) throw new System.IO.InvalidDataException();
        return raw == 0 ? -200 : raw == 65534 ? 200 : -200 + (raw - 0.5) * 400 / 65533;
    }

    private static string TraitNumber(double? value, bool percent = true) => !value.HasValue ? "Default"
        : percent ? $"{Math.Round(value.Value * 100).ToString("0", CultureInfo.InvariantCulture)}%"
        : $"{value.Value.ToString("0.#", CultureInfo.InvariantCulture)} m";

    private static void ReadHalo4PlayerTraits(ref Bits bits, bool halo2a, PlayerDetails details)
    {
        var traits = new List<PlaylistSetting>();
        var vitality = new double?[13];
        for (int i = 0; i < vitality.Length; i++) vitality[i] = TraitFloat(ref bits);
        traits.Add(new("Damage resistance", TraitNumber(vitality[0])));
        traits.Add(new("Shields", TraitNumber(vitality[1])));
        traits.Add(new("Health", TraitNumber(vitality[2])));
        traits.Add(new("Shield recharge", TraitNumber(vitality[4])));
        traits.Add(new("Health recharge", TraitNumber(vitality[5])));
        traits.Add(new("Vampirism", TraitNumber(vitality[7])));
        traits.Add(new("Headshot immunity", TraitToggle(bits.Read(2))));
        traits.Add(new("Assassination immunity", TraitToggle(bits.Read(2))));
        traits.Add(new("Invulnerable", TraitToggle(bits.Read(2))));
        bits.Skip(4);
        traits.Add(new("Weapon damage", TraitNumber(TraitFloat(ref bits))));
        traits.Add(new("Melee damage", TraitNumber(TraitFloat(ref bits))));
        OptionalTraitValues(ref bits, 20);
        traits.Add(new("Weapon pickup", TraitToggle(bits.Read(2))));
        int grenades = bits.Read(5);
        traits.Add(new("Infinite ammo", Ammo(bits.Read(2))));
        bits.Skip(24); // Equipment and ordnance toggles.
        int primary = bits.Read(8), secondary = bits.Read(8);
        bits.Skip(24); // Ability, tactical package and support upgrade.
        traits.Add(new("Player speed", TraitNumber(TraitFloat(ref bits))));
        traits.Add(new("Gravity", TraitNumber(TraitFloat(ref bits))));
        traits.Add(new("Jump height", TraitNumber(TraitFloat(ref bits))));
        TraitFloat(ref bits); // Turn speed.
        bits.Skip(4 + 2);
        int sprint = bits.Read(2);
        if (!halo2a) traits.Add(new("Sprint", TraitToggle(sprint)));
        bits.Skip(6 + (halo2a ? 2 : 0));
        traits.Add(new("Player scale", TraitNumber(TraitFloat(ref bits))));
        traits.Add(new("Active camouflage", Choice(bits.Read(3), "Default", "Disabled", "Poor", "Good", "Excellent", "Invisible")));
        bits.Skip(132 + (halo2a ? 10 : 0)); // Remaining appearance settings.
        var range = TraitFloat(ref bits);
        TraitFloat(ref bits); // Nemesis duration.
        if (halo2a) bits.Skip(1);
        traits.Add(new("Motion tracker", Radar(bits.Read(3))));
        traits.Add(new("Radar range", TraitNumber(range, false)));
        bits.Skip(14);
        AddWeapons(details, halo2a ? "halo2a" : "halo4", primary, secondary);
        details.Equipment.Add(new("Starting grenades", Choice(grenades, "Default", "Map default", "None", "1 frag", "2 frag", "1 plasma", "2 plasma", "1 pulse", "2 pulse")));
        details.Traits.AddRange(traits);
    }

    private static void AddWeapons(PlayerDetails details, string game, int primary, int secondary)
    {
        details.Equipment.Add(new("Primary weapon", Weapon(game, primary)));
        details.Equipment.Add(new("Secondary weapon", Weapon(game, secondary)));
    }

    private static void ReadLoadouts(ref Bits bits, string game, PlayerDetails details)
    {
        bool reach = game == "haloreach";
        int flags = bits.Read(reach ? 2 : 4);
        var loadouts = new List<PlaylistSetting>();
        for (int i = 0; i < 30; i++)
        {
            bool visible = bits.Read(1) != 0;
            if (bits.Read(1) == 0) bits.Skip(7);
            int primary = bits.Read(8), secondary = bits.Read(8);
            bits.Skip(reach ? 8 + 4 : 24 + 5 + 6);
            if (visible && (primary != 253 || secondary != 253) && (reach ? flags != 0 : (flags & 6) != 0))
            {
                string pair = $"{(primary == 253 ? "Default" : Weapon(game, primary))} / {(secondary == 253 ? "Default" : Weapon(game, secondary))}";
                if (!loadouts.Any(x => x.Value == pair)) loadouts.Add(new($"Loadout {loadouts.Count + 1}", pair));
            }
        }
        // Publish only after the entire loadout block passed bounds checks.
        if (!reach && (flags & 8) != 0) loadouts.Insert(0, new("Map loadouts", "Enabled"));
        if (!reach && (flags & 1) != 0) loadouts.Insert(0, new("Custom loadouts", "Enabled"));
        details.Equipment.AddRange(loadouts);
    }

    // Weapon-selection indices, not object/tag indices. Negative sentinel values
    // differ between Halo 3 and the Reach-derived games.
    private static string Weapon(string game, int id)
    {
        bool halo3 = game is "halo3" or "halo3odst";
        if (id == 255) return "None";
        if (id == (halo3 ? 253 : 252)) return "Random";
        if (id == 254) return halo3 ? "Default" : "Map default";
        if (!halo3 && id == 253) return "Default / loadout";
        if (halo3) return id switch
        {
            0 => "Battle Rifle", 1 => "Assault Rifle", 2 => "Plasma Pistol", 3 => "Spiker", 4 => "SMG",
            5 => "Plasma Rifle", 6 => "Energy Sword", 7 => "Magnum", 8 => "Needler", 9 => "Covenant Carbine",
            10 => "Rocket Launcher", 11 => "Shotgun", 12 => "Sniper Rifle", 13 => "Brute Shot",
            16 => "Spartan Laser", 17 => "None", 18 => "Gravity Hammer", 22 => "Sentinel Beam",
            23 => "Fuel Rod Gun", 25 => "Automag", 26 => "Suppressed SMG", _ => $"Unknown weapon ({id})"
        };
        string[] names = game switch
        {
            "haloreach" => ["DMR", "Assault Rifle", "Plasma Pistol", "Spiker", "Energy Sword", "Magnum", "Needler", "Plasma Rifle", "Rocket Launcher", "Shotgun", "Sniper Rifle", "Spartan Laser", "Gravity Hammer", "Plasma Repeater", "Needle Rifle", "Focus Rifle", "Plasma Launcher", "Concussion Rifle", "Grenade Launcher", "Golf Club", "Fuel Rod Gun", "Machine Gun Turret", "Plasma Turret", "Target Locator"],
            "halo4" => ["DMR", "Assault Rifle", "Plasma Pistol", "Unused weapon", "Energy Sword", "Magnum", "Needler", "Unused weapon", "Rocket Launcher", "Shotgun", "Sniper Rifle", "Spartan Laser", "Gravity Hammer", "Storm Rifle", "Incineration Cannon", "Target Designator", "Beam Rifle", "Sticky Detonator", "Plasma Turret", "Golf Club", "Concussion Rifle", "Machine Gun Turret", "Plasma Turret", "Target Designator", "LightRifle", "Scattershot", "Binary Rifle", "Suppressor", "Railgun", "Unused weapon", "Storm Rifle", "Unused weapon", "Unused weapon", "Incineration Cannon", "Covenant Carbine", "Beam Rifle", "Sticky Detonator", "SAW", "Fuel Rod Gun", "Boltshot", "Unused weapon", "Concussion Rifle", "Fuel Rod Gun", "Battle Rifle", "Suppressor", "Flagnum", "Flood Talons"],
            _ => []
        };
        if ((uint)id < names.Length && names[id] != "Unused weapon") return names[id];
        if (game == "halo2a") return id switch
        {
            0 => "Assault Rifle", 2 => "Energy Sword", 3 => "Magnum", 4 => "Survivor Magnum", 5 => "Needler", 7 => "Rocket Launcher",
            8 => "Shotgun", 9 => "Survivor Shotgun", 10 => "Sniper Rifle", 13 => "Beam Rifle", 14 => "SMG", 16 => "Battle Rifle", 18 => "Suppressed SMG",
            19 => "Brute Shot", 20 => "Sniper Rifle", _ => $"Unknown weapon ({id})"
        };
        return $"Unknown weapon ({id})";
    }
}
