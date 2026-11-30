using System.Buffers.Binary;
using System.IO;
using System.Text;

namespace HaloToolbox;

/// <summary>
/// Reads the recording player's K/D/A straight from a Halo: Reach, Halo 4 or Halo 2 Anniversary
/// Theater film. Port of MCCTheaterCapture's OtherFilmEventIndex (shell/OtherFilmEventIndex.cs)
/// with its map string-ID reader (shell/MapStringIds.cs).
///
/// These titles have no replicated scoreboard like Halo 3's statborg. Instead the film carries
/// game "incidents" (the announcer/medal events) whose names are string IDs resolved from the
/// installed MCC .map file. Counted per film:
///   kill   – cause = killer, effect = victim (all titles)
///   death  – Reach: cause = killer, effect = victim; Halo 4 / H2A: cause = victim, effect = killer
///   assist – cause = assister, effect = victim
///
/// The films only carry the incidents the recording machine was told about: Halo 4 / H2A keep
/// just the incidents involving the recording player, and Reach keeps every kill but only the
/// recorder's deaths and assists. So the stats are only complete for the player who saved the
/// film; <see cref="FilmStats.Recorder"/> says who that is.
/// </summary>
public static class OtherFilmStatsReader
{
    public sealed record RosterPlayer(int Slot, string Xuid, string Gamertag);

    public sealed record FilmStats(
        string GameKey, string Map, IReadOnlyList<RosterPlayer> Roster, RosterPlayer Recorder,
        int Kills, int Deaths, int Assists, bool Finished, int Records);

    private sealed record Title(string GameKey, string EngineFolder, int HeaderBytes, ushort Major, ushort Minor,
        int MapOffset, int TickOffset, bool IsReach, bool IsH2A);

    private static readonly Title Reach = new("HaloReach", "haloreach", 0x1f520, 0x360e, 2, 0x5ec, 0x11c, true, false);
    private static readonly Title Halo4 = new("Halo4", "halo4", 0x2d4e0, 0x4c8f, 1, 0x1d204, 0x11c, false, false);
    private static readonly Title Halo2A = new("Halo2A", "groundhog", 0x2d4e0, 0x5530, 1, 0x1d204, 0x11c, false, true);
    private static readonly Title[] Titles = { Reach, Halo4, Halo2A };

    // Map string tables are a few MB to read; keep the incident names per map file.
    private static readonly object CacheLock = new();
    private static readonly Dictionary<string, (DateTime Stamp, Dictionary<uint, string> Names)> MapCache =
        new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Null when the file is not a Reach / Halo 4 / H2A film. Throws <see cref="InvalidDataException"/>
    /// when the film is one, but cannot be decoded with certainty (or the map is not installed).
    /// </summary>
    public static FilmStats? TryRead(string path, string mccRoot)
    {
        byte[] bytes = File.ReadAllBytes(path);
        var header = FindHeader(bytes);
        if (header is null) return null;
        return Read(bytes, header.Value.Title, header.Value.Offset, names => ResolveMapNames(mccRoot, header.Value.Title, names));
    }

    /// <summary>Decodes with a caller-supplied map string table (tests).</summary>
    internal static FilmStats Read(byte[] bytes, Func<string, IReadOnlyDictionary<uint, string>> mapNames)
    {
        var header = FindHeader(bytes) ?? throw new InvalidDataException("Not a Reach, Halo 4 or H2A film.");
        return Read(bytes, header.Title, header.Offset, mapNames);
    }

    private static FilmStats Read(byte[] b, Title title, int headerOffset, Func<string, IReadOnlyDictionary<uint, string>> mapNames)
    {
        var h = b.AsSpan(headerOffset, title.HeaderBytes);
        int totalTicks = BinaryPrimitives.ReadInt32LittleEndian(h[title.TickOffset..]);
        if (totalTicks is < 1 or > 2592000) throw new InvalidDataException("Film tick count is out of range.");
        string map = MapName(h, title);
        var strings = mapNames(map);
        var roster = Roster(h, title);

        // ── Chunks: author (chdr) and the update stream (flmd) ──
        int p = 0, dataStart = -1, dataEnd = -1;
        string author = "";
        for (int count = 0; count < 64 && p + 12 <= b.Length; count++)
        {
            string tag = Encoding.ASCII.GetString(b, p, 4);
            uint size = tag == "flmd" ? BinaryPrimitives.ReadUInt32LittleEndian(b.AsSpan(p + 4)) : BinaryPrimitives.ReadUInt32BigEndian(b.AsSpan(p + 4));
            long extent = size + (tag == "flmd" ? 4L : 0L);
            if (size < 12 || extent > b.Length - p) throw new InvalidDataException("Invalid film chunk extent.");
            if (tag == "chdr")
            {
                if (size < 0x60) throw new InvalidDataException("Invalid film author header.");
                author = Convert.ToHexString(b, p + 0x50, 8).ToLowerInvariant();
            }
            if (tag == "flmd") { dataStart = p + 16; dataEnd = (int)(p + extent); break; }
            p = (int)(p + extent);
        }
        if (author.Length == 0 || author == "0000000000000000") throw new InvalidDataException("Film has no author identity.");
        if (dataStart < 0) throw new InvalidDataException("Film has no update stream.");
        var recorders = roster.Values.Where(r => r.Xuid == author).ToList();
        if (recorders.Count != 1) throw new InvalidDataException("The film's author is not exactly one player in it.");
        var recorder = recorders[0];
        var startRoster = roster.Values.OrderBy(r => r.Slot).ToList();

        // ── Records ──
        int kills = 0, deaths = 0, assists = 0, update = 0;
        bool finished = false;
        var reachLocalSlots = new HashSet<int>();
        bool reachSlotsMayChange = false;
        var sequences = new SequenceHistory(title.IsReach ? 8 : 9);
        p = dataStart;
        while (p < dataEnd)
        {
            if (dataEnd - p < 4) throw new InvalidDataException("Truncated film record header.");
            uint packed = BinaryPrimitives.ReadUInt32LittleEndian(b.AsSpan(p));
            int length = (int)(packed & 0x3fffffff);
            if (packed >> 30 != 0 || length is < 1 or > 1048576 || length > dataEnd - p - 4)
                throw new InvalidDataException("Unsupported film record type or extent.");
            byte[] record = b.AsSpan(p + 4, length).ToArray();
            p += 4 + length;

            var commands = title.IsReach ? ReachFrame(record, update) : LaterFrame(record, update, title.IsH2A);
            foreach (var command in commands)
            {
                if (command.Management)
                {
                    // Reach's join/leave commands are not decoded; the local-slot check below
                    // rejects the film if the recorder's slot appears to change.
                    if (title.IsReach) reachSlotsMayChange = true;
                    else CheckPlayerProperties(command, roster);
                    continue;
                }
                if (command.Kind != 1) continue;
                var incident = Incident(command.Payload, title.IsReach);
                if (incident is null) continue;
                var (id, queue, cause, effect) = incident.Value;
                if (!sequences.Accept(queue)) continue;              // resent incident
                if (!strings.TryGetValue(id & NameMask, out string? name)) continue;

                int me = roster.TryGetValue(recorder.Slot, out var cur) && cur.Xuid == recorder.Xuid ? recorder.Slot
                    : roster.Values.FirstOrDefault(r => r.Xuid == recorder.Xuid)?.Slot ?? -1;
                switch (name)
                {
                    case "kill":
                        if (cause == me && me >= 0) kills++;
                        break;
                    case "death":
                        int victim = title.IsReach ? effect : cause;
                        if (title.IsReach && victim >= 0) reachLocalSlots.Add(victim);
                        if (victim == me && me >= 0) deaths++;
                        break;
                    case "assist":
                        if (title.IsReach && cause >= 0) reachLocalSlots.Add(cause);
                        if (cause == me && me >= 0) assists++;
                        break;
                    case "game_over" or "game_over_win" or "game_over_lose" or "game_over_tie":
                        finished = true;
                        break;
                }
            }
            update++;
            if (update > totalTicks) throw new InvalidDataException("Film contains more updates than its header.");
        }
        if (update != totalTicks) throw new InvalidDataException("Film update count does not match its header.");

        // Reach only emits death/assist for the local player: they must all name the recorder.
        if (title.IsReach && reachLocalSlots.Any(s => s != recorder.Slot))
            throw new InvalidDataException("Recording player's slot changed during the film.");
        if (title.IsReach && reachSlotsMayChange && reachLocalSlots.Count == 0)
            throw new InvalidDataException("Players joined or left and nothing confirms the recording player's slot.");

        return new FilmStats(title.GameKey, map, startRoster, recorder, kills, deaths, assists, finished, update);
    }

    // ── Header ────────────────────────────────────────────────────────────────

    private static (Title Title, int Offset)? FindHeader(byte[] b)
    {
        if (b.Length < 12 || Encoding.ASCII.GetString(b, 0, 4) != "_blf") return null;
        int p = 0;
        for (int count = 0; count < 64 && p + 12 <= b.Length && p < 1048576; count++)
        {
            string tag = Encoding.ASCII.GetString(b, p, 4);
            uint size = tag == "flmd" ? BinaryPrimitives.ReadUInt32LittleEndian(b.AsSpan(p + 4)) : BinaryPrimitives.ReadUInt32BigEndian(b.AsSpan(p + 4));
            if (size < 12 || size > b.Length - p) return null;
            if (tag == "flmh")
            {
                ushort major = BinaryPrimitives.ReadUInt16BigEndian(b.AsSpan(p + 8));
                ushort minor = BinaryPrimitives.ReadUInt16BigEndian(b.AsSpan(p + 10));
                var t = Titles.FirstOrDefault(t => t.HeaderBytes == size && t.Major == major && t.Minor == minor);
                return t is null ? null : (t, p);
            }
            if (tag is "flmd" or "_eof") return null;
            p += (int)size;
        }
        return null;
    }

    private static string MapName(ReadOnlySpan<byte> h, Title title)
    {
        string resource = Encoding.ASCII.GetString(h.Slice(title.MapOffset, 0x54)).Split('\0')[0];
        string[] parts = resource.Replace('\\', '/').Split('/');
        if (parts.Length != 3 || !parts[0].Equals(title.EngineFolder, StringComparison.OrdinalIgnoreCase) ||
            !parts[1].Equals("maps", StringComparison.OrdinalIgnoreCase) || parts[2].Length == 0 ||
            parts[2].Any(c => !(char.IsAsciiLetterOrDigit(c) || c == '_')))
            throw new InvalidDataException("Film map reference is unsupported.");
        return parts[2];
    }

    private static Dictionary<int, RosterPlayer> Roster(ReadOnlySpan<byte> h, Title title)
    {
        var result = new Dictionary<int, RosterPlayer>();
        int begin = title.IsReach ? 0x870 : 0x2c060, stride = title.IsReach ? 0xa0 : 0x148;
        for (int slot = 0; slot < 16; slot++)
        {
            int p = begin + slot * stride;
            if (BinaryPrimitives.ReadUInt32LittleEndian(h[p..]) == 0) continue;
            string id = Convert.ToHexString(h.Slice(p + 0x16, 8)).ToLowerInvariant();
            string name = Encoding.Unicode.GetString(h.Slice(p + 0x20, 32)).Split('\0')[0];
            if (name.Length == 0 || name.Any(char.IsControl) || id == "0000000000000000" || result.Values.Any(r => r.Xuid == id))
                throw new InvalidDataException("Invalid or duplicate film player identity.");
            result.Add(slot, new(slot, id, name));
        }
        return result;
    }

    // ── Map string IDs (cache v13) ────────────────────────────────────────────

    private const uint IndexMask = (1u << 19) - 1;
    private const uint NameMask = (1u << 27) - 1;

    private static IReadOnlyDictionary<uint, string> ResolveMapNames(string mccRoot, Title title, string map)
    {
        if (string.IsNullOrWhiteSpace(mccRoot)) throw new InvalidDataException("MCC installation folder is not set.");
        string root = mccRoot.TrimEnd('\\', '/');
        string maps = Path.Combine(root, title.EngineFolder, "maps");
        if (!Directory.Exists(maps)) maps = Path.Combine(root, "Content", title.EngineFolder, "maps");
        string path = Path.Combine(maps, map + ".map");
        if (!File.Exists(path)) throw new InvalidDataException($"Map {map} is not installed.");
        var stamp = File.GetLastWriteTimeUtc(path);
        lock (CacheLock)
            if (MapCache.TryGetValue(path, out var hit) && hit.Stamp == stamp) return hit.Names;
        var names = ReadMapStrings(path, title);
        lock (CacheLock) MapCache[path] = (stamp, names);
        return names;
    }

    private static Dictionary<uint, string> ReadMapStrings(string mapPath, Title title)
    {
        int headerSize = title.IsReach ? 0xA000 : 0x1E000;
        int maskOffset = title.IsReach ? 0x4CC : 0x4C4;
        using var file = new FileStream(mapPath, FileMode.Open, FileAccess.Read, FileShare.Read);
        if (file.Length < headerSize || file.Length > uint.MaxValue) throw new InvalidDataException("MCC map extent is unsupported.");
        byte[] header = new byte[headerSize];
        file.ReadExactly(header);
        uint U32(int p) => BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(p, 4));
        if (!header.AsSpan(0, 4).SequenceEqual("daeh"u8) || U32(4) != 13 ||
            !header.AsSpan(headerSize - 4, 4).SequenceEqual("toof"u8) || U32(8) != file.Length)
            throw new InvalidDataException("Unsupported MCC map header.");

        uint count = U32(0x30), stringBytes = U32(0x38), namespaceCount = U32(0x40);
        if (count is < 1 or > 1_000_000 || stringBytes is < 1 or > 64 * 1024 * 1024 || namespaceCount is < 2 or > 256)
            throw new InvalidDataException("MCC string metadata exceeds supported bounds.");
        uint mask = U32(maskOffset), debugBase = U32(maskOffset + 16), debugSize = U32(maskOffset + 20);
        long debugPhysical = unchecked(debugBase + mask);
        if (debugSize == 0 || debugPhysical < headerSize || debugPhysical > file.Length || debugSize > file.Length - debugPhysical)
            throw new InvalidDataException("MCC debug section lies outside the map.");

        byte[] ReadRange(uint pointer, long size)
        {
            if (size < 1 || size > 64 * 1024 * 1024 || pointer < debugBase || (ulong)pointer + (ulong)size > (ulong)debugBase + debugSize)
                throw new InvalidDataException("MCC string pointer lies outside its debug section.");
            long physical = unchecked(pointer + mask);
            if (physical < debugPhysical || size > file.Length - physical) throw new InvalidDataException("MCC string extent is invalid.");
            file.Position = physical;
            byte[] data = new byte[size];
            file.ReadExactly(data);
            return data;
        }
        byte[] indexes = ReadRange(U32(0x3C), (long)count * 4);
        byte[] strings = ReadRange(U32(0x34), stringBytes);
        byte[] namespaces = ReadRange(U32(0x44), (long)namespaceCount * 4);

        var counts = new int[namespaceCount];
        int prefix = 0;
        for (int i = 0; i < counts.Length; i++)
        {
            counts[i] = (int)(BinaryPrimitives.ReadUInt32LittleEndian(namespaces.AsSpan(i * 4)) & IndexMask);
            prefix = checked(prefix + counts[i]);
            if (prefix > count) throw new InvalidDataException("MCC string namespaces exceed the string table.");
        }
        var keys = new uint[count];
        int global = 0;
        for (; global < counts[0]; global++) keys[global] = (uint)global;
        for (int ns = 1; ns < counts.Length; ns++)
            for (uint local = 0; local < counts[ns]; local++) keys[global++] = ((uint)ns << 19) | local;
        for (uint local = (uint)counts[0]; global < keys.Length; global++, local++) keys[global] = local;

        // Only ASCII incident names are needed; any other string is skipped, not fatal.
        var values = new Dictionary<uint, string>((int)count);
        for (int i = 0; i < keys.Length; i++)
        {
            uint position = BinaryPrimitives.ReadUInt32LittleEndian(indexes.AsSpan(i * 4));
            if (position == uint.MaxValue || position >= strings.Length) continue;
            int start = (int)position;
            int end = strings.AsSpan(start, Math.Min(strings.Length - start, 4097)).IndexOf((byte)0);
            if (end <= 0 || end > 4096) continue;
            var span = strings.AsSpan(start, end);
            bool ascii = true;
            foreach (byte c in span) if (c is < 0x20 or > 0x7e) { ascii = false; break; }
            if (ascii) values[keys[i]] = Encoding.ASCII.GetString(span);
        }
        return values;
    }

    // ── Update stream (OtherFilmEventIndex) ───────────────────────────────────

    private sealed record Command(int Kind, byte[] Payload, bool Management = false);
    private sealed record Queue(int End, List<Command> Commands);

    /// <summary>Incident sequence de-duplication (resent incidents share a sequence number).</summary>
    private sealed class SequenceHistory(int width)
    {
        private readonly int _modulus = 1 << width;
        private long? _highest;
        private readonly HashSet<long> _seen = new();

        public bool Accept(int wire)
        {
            if (wire < 0 || wire >= _modulus) throw new InvalidDataException("Unsequenced film incident.");
            long sequence = wire;
            if (_highest is long prior)
            {
                int delta = wire - (int)(prior & (_modulus - 1));
                if (delta == _modulus / 2 || delta == -_modulus / 2) throw new InvalidDataException("Ambiguous incident sequence wrap.");
                if (delta > _modulus / 2) delta -= _modulus;
                else if (delta < -_modulus / 2) delta += _modulus;
                sequence = prior + delta;
                if (sequence < prior - 32 && !_seen.Contains(sequence)) throw new InvalidDataException("Incident reordering exceeds the supported history.");
            }
            if (!_seen.Add(sequence)) return false;
            _highest = Math.Max(_highest ?? sequence, sequence);
            long oldest = _highest.Value - _modulus / 2;
            _seen.RemoveWhere(s => s < oldest);
            return true;
        }
    }

    private sealed class Bits(byte[] bytes, int position = 0)
    {
        public int Position = position;
        public int Remaining => checked(bytes.Length * 8 - Position);

        public int Read(int count)
        {
            if (count is < 0 or > 32 || count > Remaining) throw new InvalidDataException("Truncated film bit field.");
            uint value = 0;
            while (count > 0)
            {
                int take = Math.Min(count, 8 - Position % 8);
                value = value << take | (uint)((bytes[Position / 8] >> (8 - Position % 8 - take)) & ((1 << take) - 1));
                Position += take; count -= take;
            }
            return unchecked((int)value);
        }

        public bool Flag() => Read(1) != 0;

        public void Skip(int count)
        {
            if (count < 0 || count > Remaining) throw new InvalidDataException("Film field exceeds its record.");
            Position += count;
        }

        public byte[] Bytes(int length)
        {
            if (length < 0 || length > Remaining / 8) throw new InvalidDataException("Truncated film command payload.");
            byte[] result = new byte[length];
            for (int i = 0; i < length; i++) result[i] = (byte)Read(8);
            return result;
        }

        public void End()
        {
            if (Remaining > 7 || Read(Remaining) != 0) throw new InvalidDataException("Unsupported film fields or nonzero padding.");
        }
    }

    private static Queue ReadQueue(byte[] data, int start, int flags, int overhead)
    {
        var r = new Bits(data, start);
        int count = r.Read(12), allocation = r.Read(17);
        r.Skip(flags);
        if ((long)count * (overhead + 1) > allocation || (long)count * 57 > r.Remaining) throw new InvalidDataException("Invalid command queue allocation.");
        int used = 0;
        var commands = new List<Command>(count);
        for (int i = 0; i < count; i++)
        {
            int kind = r.Read(4); r.Skip(16); r.Skip(16); int length = r.Read(13);
            if (kind == 0 || length == 0) throw new InvalidDataException("Invalid film command header.");
            commands.Add(new(kind, r.Bytes(length)));
            used = checked(used + overhead + length);
        }
        if (used != allocation) throw new InvalidDataException("Command queue allocation does not match its payloads.");
        return new(r.Position, commands);
    }

    private static List<Command> Commands(Queue a, Queue b)
    {
        // Queue A is management (player properties, kind 9); queue B is replication
        // (event/create/update/destroy, kinds 1-4). Only the incident events (kind 1) are read;
        // other replication kinds are length-delimited, so skipping them is safe.
        if (a.Commands.Any(c => c.Kind != 9))
            throw new InvalidDataException("Film contains unsupported management commands.");
        return a.Commands.Select(c => c with { Management = true }).Concat(b.Commands).ToList();
    }

    private static (uint Id, int Queue, int Cause, int Effect)? Incident(byte[] bytes, bool reach)
    {
        var r = new Bits(bytes);
        int type = r.Read(7), refs = r.Read(2);
        if (refs > 2 || type > (reach ? 0x47 : 0x7f)) throw new InvalidDataException("Unsupported film event header.");
        for (int i = 0; i < refs; i++) if (r.Flag()) r.Skip(27);
        if (type != (reach ? 14 : 20)) return null;
        uint id = unchecked((uint)r.Read(32));
        r.Skip(reach ? 6 : 8);
        int cause = r.Flag() ? -1 : r.Read(4), effect = r.Flag() ? -1 : r.Read(4);
        r.Skip(reach ? 5 + 5 + 7 + 3 + 11 : 16 + 16 + 7 + 3 + 11 + 2);
        if (!r.Flag()) r.Skip(16);
        int queue;
        if (reach) queue = r.Flag() ? -1 : r.Read(8);
        else { if (!r.Flag()) r.Skip(5); queue = r.Flag() ? -1 : r.Read(9); }
        r.End();
        return (id, queue, cause, effect);
    }

    private static List<Command> ReachFrame(byte[] bytes, int update)
    {
        var r = new Bits(bytes);
        if (r.Flag()) throw new InvalidDataException("Reach actor-control input is unsupported.");
        if (r.Flag()) Mask(r, 17, () => r.Skip(48));
        if (r.Flag()) Mask(r, 16, () => ReachAction(r));
        Mask(r, 17, () => r.Skip(4));
        if (r.Flag()) throw new InvalidDataException("Reach extension input is unsupported.");
        for (int i = 0; i < 4; i++) if (r.Flag()) { r.Skip(32); r.Skip(r.Read(32)); }
        if (r.Read(32) != update) throw new InvalidDataException("Reach update clock is discontinuous.");
        r.Skip(5);
        if (r.Flag()) Mask(r, 16, () => ReachPlayer(r));
        r.Skip(4);
        var a = ReadQueue(bytes, r.Position, 0, 32);
        var b = ReadQueue(bytes, a.End, 2, 32);
        r.Position = b.End; r.End();
        return Commands(a, b);
    }

    private static List<Command> LaterFrame(byte[] bytes, int update, bool h2a)
    {
        var r = new Bits(bytes);
        if (r.Read(32) != update) throw new InvalidDataException("Film update clock is discontinuous.");
        r.Skip(5);
        Mask(r, 16, () => LaterPlayer(r, h2a));
        if (r.Flag()) throw new InvalidDataException("Actor-control input is unsupported.");
        if (r.Flag()) Mask(r, 17, () => r.Skip(48));
        if (r.Flag()) Mask(r, 16, () => LaterAction(r));
        Mask(r, 17, () => r.Skip(4));
        if (r.Flag()) throw new InvalidDataException("Extension input is unsupported.");
        r.Skip(4);
        for (int i = 0; i < 4; i++) if (r.Flag()) { r.Skip(32); r.Skip(r.Read(32)); }
        var a = ReadQueue(bytes, r.Position, 0, 16);
        var b = ReadQueue(bytes, a.End, 2, 16);
        r.Position = b.End; r.End();
        return Commands(a, b);
    }

    private static void Mask(Bits r, int width, Action action)
    {
        int mask = r.Read(width);
        for (int i = 0; i < width; i++) if ((mask & (1 << i)) != 0) action();
    }

    private static void Direction(Bits r, int width) { if (!r.Flag()) r.Skip(width); }

    private static void ReachAction(Bits r)
    {
        int flags = r.Read(2); r.Skip(27); if (r.Flag()) r.Skip(27); if ((flags & 2) == 0) return;
        throw new InvalidDataException("Reach map-dependent action coordinates are unsupported.");
    }

    private static void ReachPlayer(Bits r)
    {
        if (r.Flag()) r.Skip(2); if (r.Flag()) r.Skip(48); if (r.Flag()) r.Skip(32);
        r.Skip(25); if (r.Flag()) r.Skip(12); r.Skip(10); if (r.Flag()) r.Skip(5);
        bool flags = r.Flag(); r.Skip(1); if (flags) r.Skip(10); r.Skip(2);
        if (r.Flag()) { r.Skip(5); if (r.Flag()) r.Skip(5); }
        r.Skip(3); Direction(r, 2); Direction(r, 2); Direction(r, 1); r.Skip(2);
        if (r.Flag()) throw new InvalidDataException("Reach map-dependent unit selection is unsupported.");
        if (r.Flag())
            for (int i = 0; i < 3; i++)
            {
                int kind = r.Read(4); if (kind == 0) continue; r.Skip(32);
                if (kind is 2 or 10) r.Skip(4); else if (kind is 5 or 6 or 9) Direction(r, 6);
            }
        if (r.Flag())
        {
            if (r.Flag()) { int kind = r.Read(2); if (kind == 1) { r.Skip(32); if (r.Flag()) r.Skip(5); } else if (kind == 2) r.Skip(32); }
            r.Skip(8); if ((r.Read(3) & 2) != 0) Direction(r, 34);
        }
        if (r.Flag()) r.Skip(4);
        r.Skip(34);
    }

    private static void LaterPlayer(Bits r, bool h2a)
    {
        if (r.Flag()) r.Skip(2); if (r.Flag()) r.Skip(50); if (r.Flag()) r.Skip(40);
        r.Skip(25); if (r.Flag()) r.Skip(12); r.Skip(10); if (r.Flag()) r.Skip(5);
        bool flags = r.Flag(); r.Skip(1); if (flags) r.Skip(10); r.Skip(2);
        if (r.Flag()) { r.Skip(5); if (r.Flag()) r.Skip(5); }
        r.Skip(3); Direction(r, 2); Direction(r, 2); r.Skip(3); Direction(r, 3); r.Skip(2);
        if (r.Flag()) throw new InvalidDataException("Map-dependent unit selection is unsupported.");
        r.Skip(6);
        if (r.Flag())
            for (int i = 0; i < 3; i++)
            {
                int kind = r.Read(5); if (kind == 0) continue; r.Skip(32);
                if (kind is 5 or 8 or 13) r.Skip(4);
                else if (kind is 9 or 10 or 12 or 18) { if (r.Flag()) r.Skip(6); }
            }
        if (r.Flag())
        {
            if (r.Flag()) { int kind = r.Read(2); if (kind == 1) { r.Skip(32); if (r.Flag()) r.Skip(6); } else if (kind == 2) r.Skip(32); }
            r.Skip(8); if ((r.Read(3) & 2) != 0) Direction(r, 34);
        }
        if (r.Flag()) r.Skip(4);
        if (r.Flag()) r.Skip(384);
        r.Skip(h2a ? 39 : 40);
    }

    private static void LaterAction(Bits r)
    {
        int flags = r.Read(2); r.Skip(27); if (r.Flag()) r.Skip(27); if ((flags & 2) == 0) return;
        throw new InvalidDataException("Map-dependent action coordinates are unsupported.");
    }

    // Halo 4 / H2A player-property command: slot 4, XUID 64, operation 3.
    // 1 = swap two slots, 3 = join/leave, 4 = property change.
    private static void CheckPlayerProperties(Command command, Dictionary<int, RosterPlayer> roster)
    {
        var r = new Bits(command.Payload);
        int slot = r.Read(4);
        string id = Convert.ToHexString(r.Bytes(8)).ToLowerInvariant();
        int operation = r.Read(3);
        roster.TryGetValue(slot, out var player);
        const string empty = "0000000000000000";
        if (operation == 1)
        {
            int other = r.Read(4);
            string otherId = Convert.ToHexString(r.Bytes(8)).ToLowerInvariant();
            roster.TryGetValue(other, out var right);
            if (slot == other || (player?.Xuid ?? empty) != id || (right?.Xuid ?? empty) != otherId)
                throw new InvalidDataException("Ambiguous recorded player slot swap.");
            r.End();
            if (right is null) roster.Remove(slot); else roster[slot] = right with { Slot = slot };
            if (player is null) roster.Remove(other); else roster[other] = player with { Slot = other };
            return;
        }
        if (operation is not (3 or 4) || id == empty || roster.Values.Any(x => x.Slot != slot && x.Xuid == id))
            throw new InvalidDataException("Unsupported recorded player identity transition.");
        if (operation == 4)
        {
            if (player?.Xuid != id) throw new InvalidDataException("Player properties changed an unverified XUID.");
            return;
        }
        bool left = r.Flag();
        if (left) { if (player?.Xuid == id) roster.Remove(slot); return; }
        if (player is not null && player.Xuid != id) throw new InvalidDataException("An active player slot was replaced without a recorded departure.");
        roster[slot] = player?.Xuid == id ? player : new(slot, id, "");
    }
}
