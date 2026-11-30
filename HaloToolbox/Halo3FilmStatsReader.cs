using System.IO;
using System.Text;

namespace HaloToolbox;

/// <summary>
/// Reads each player's final score / kills / deaths / assists straight out of an MCC Halo 3
/// theater film (.mov / .film), without MCC, map files, or any network service.
///
/// Ported from MCCTheaterViewer's decoder (desktop/web/decoder-worker.js):
///   tools/halo3-film-decoder.cjs      record framing + per-record bit layout (decode / parseFilm)
///   tools/halo3-queue-decoder.cjs     queue item header (entity type, gamestate datum, update mask)
///   tools/halo3-game-state-decoder.cjs statborg grammar (entity type 12)
///   tools/combat-scoreboard.cjs       latest statborg values per slot, frozen at "finalized"
///   tools/film-initial-roster.cjs     slot → gamertag from the flmh game-options roster
///   native-scoreboard.js              channel meaning: 0 round score, 1 game total, 2 kills,
///                                     3 deaths, 6 assists, 7 rounds won
///
/// Only the parts needed to reach the event queues are decoded; every queue item other than
/// statborg is skipped by its declared byte length. The format's own consistency rules are
/// enforced (exact record consumption, zero padding, queue size totals, statborg mask match,
/// header tick count), so a layout this reader does not understand fails instead of yielding
/// wrong numbers. Halo 3 only: other titles use a different film header and return null.
/// </summary>
public static class Halo3FilmStatsReader
{
    public sealed record PlayerLine(int Slot, string Gamertag, string Xuid, int Score, int Kills, int Deaths, int Assists);

    public sealed record FilmStats(IReadOnlyList<PlayerLine> Players, bool Finalized, int Records);

    private const int FlmhOffset = 0x188;
    private const int FlmhSize = 0xFC80;
    private const int StatborgEntityType = 12;

    /// <summary>Null when the file is not a Halo 3 film this reader supports.</summary>
    public static FilmStats? TryRead(string path)
    {
        byte[] bytes = File.ReadAllBytes(path);
        return IsHalo3Film(bytes) ? Read(bytes) : null;
    }

    public static bool IsHalo3Film(byte[] b) =>
        b.Length >= 0xFE20 &&
        Ascii(b, 0, 4) == "_blf" &&
        b.Length >= FlmhOffset + 12 &&
        Ascii(b, FlmhOffset, 4) == "flmh" &&
        ReadU32BE(b, FlmhOffset + 4) == FlmhSize &&
        ReadU16BE(b, FlmhOffset + 8) == 10 &&
        ReadU16BE(b, FlmhOffset + 10) == 1;

    public static FilmStats Read(byte[] b)
    {
        if (!IsHalo3Film(b)) throw new InvalidDataException("Not a supported Halo 3 film header (flmh v10.1).");

        // ── Chunks (parseFilm) ────────────────────────────────────────────────
        int p = 0, flmdOffset = -1, flmdSize = 0;
        bool sawEof = false;
        while (p + 12 <= b.Length)
        {
            string tag = Ascii(b, p, 4);
            long size = tag == "flmd" ? ReadU32LE(b, p + 4) : ReadU32BE(b, p + 4);
            if (size < 12 || p + size > b.Length) throw new InvalidDataException("Invalid chunk size.");
            if (tag == "flmd") { flmdOffset = p; flmdSize = (int)size; }
            p += (int)size;
            if (tag == "_eof") { sawEof = true; break; }
        }
        if (!sawEof) throw new InvalidDataException("Missing _eof chunk.");
        if (flmdOffset < 0) throw new InvalidDataException("Missing flmd chunk.");

        var roster = ReadInitialRoster(b);

        // ── Records ───────────────────────────────────────────────────────────
        var latest = new int[16][];
        bool finalized = false;
        int records = 0;
        int end = flmdOffset + flmdSize;
        p = flmdOffset + 12;
        while (p < end)
        {
            if (p + 4 > end) throw new InvalidDataException("Truncated record header.");
            uint packed = ReadU32LE(b, p);
            uint type = packed >> 30, size = packed & 0x3FFFFFFF;
            if (type != 0) throw new InvalidDataException("Unsupported saved-state record.");
            if (size == 0 || p + 4 + size > end) throw new InvalidDataException("Invalid record size.");

            var record = new BitReader(b, p + 4, (int)size);
            uint update = DecodeRecord(record, latest, ref finalized);
            if (update != records) throw new InvalidDataException("Unexpected update counter sequence.");
            records++;
            p += 4 + (int)size;
        }
        if (records != ReadU32LE(b, 0x220)) throw new InvalidDataException("Header tick count mismatch.");

        var players = roster
            .Select(r => latest[r.Slot] is { } c
                ? new PlayerLine(r.Slot, r.Gamertag, r.Xuid, c[1], c[2], c[3], c[6])
                : new PlayerLine(r.Slot, r.Gamertag, r.Xuid, 0, 0, 0, 0))
            .ToList();
        return new FilmStats(players, finalized, records);
    }

    // ── One record (halo3-film-decoder.cjs decode) ────────────────────────────

    private static uint DecodeRecord(BitReader r, int[][] latest, ref bool finalized)
    {
        if (r.Get(1) != 0) throw new InvalidDataException("Actor data is not supported.");

        if (r.Get(1) != 0)                                   // machine updates
        {
            uint mask = (uint)r.Get(17);
            for (int i = 0; i < 17; i++) if ((mask & (1u << i)) != 0) r.Skip(48);
        }

        if (r.Get(1) != 0) throw new InvalidDataException("Prediction data is not supported.");

        if (r.Get(1) != 0)                                   // camera update
        {
            ulong kind = r.Get(2);
            if (kind != 0) r.Skip(5);
            if (kind == 2) r.Skip(32 * 6 + 1);
        }

        for (int i = 0; i < 4; i++)                          // optional payloads
        {
            if (r.Get(1) == 0) continue;
            r.Skip(32);
            ulong bits = r.Get(32);
            if (bits > (ulong)r.Remaining) throw new InvalidDataException("Optional payload outside record.");
            r.Skip((int)bits);
        }

        uint update = (uint)r.Get(32);                       // simulation update header
        r.Skip(4);
        uint players = r.Get(1) != 0 ? (uint)r.Get(16) : 0;
        for (int i = 0; i < 16; i++)
            if ((players & (1u << i)) != 0) SkipPlayerAction(r);

        r.Skip(64);                                          // game clock + random
        if (r.Get(1) != 0) throw new InvalidDataException("Verification data is not supported.");

        for (int q = 0; q < 2; q++)                          // event queues
        {
            int count = (int)r.Get(12);
            int declared = (int)r.Get(17);
            int derived = 0;
            for (int k = 0; k < count; k++)
            {
                int itemType = (int)r.Get(4);
                int n = (int)r.Get(10);
                derived += n + 32;
                if ((itemType == 2 || itemType == 3) && n > 0 && r.Peek(5) == StatborgEntityType)
                    ReadStatborg(r.ReadBytes(n), itemType, latest, ref finalized);
                else
                    r.Skip(n * 8);
            }
            if (derived != declared) throw new InvalidDataException("Queue allocation size mismatch.");
        }

        int padding = r.Remaining;
        if (padding < 0 || padding > 7) throw new InvalidDataException("Unexpected record remainder.");
        if (padding > 0 && r.Get(padding) != 0) throw new InvalidDataException("Nonzero record padding.");
        return update;
    }

    private static void SkipPlayerAction(BitReader r)
    {
        if (r.Get(1) != 0) r.Skip(4);                        // context
        r.Skip(34 + 18 + 13 + 12 + 5 + 5);                   // controls, flags, yaw, pitch, throttle
        if (r.Get(1) != 0) r.Skip(10);                       // rotation
        r.Skip(1 + 2 + 5 * 4 + 5 + 3 + 3 + 3 + 2);           // locked, rotation flags, triggers, weapons, grenade, zoom
        ulong contextType = r.Get(4);
        if (contextType != 0) r.Skip(32);
        if (contextType is 1 or 9) r.Skip(4);
        else if (contextType is 4 or 5 or 8) r.Skip(6);
        if (r.Get(1) != 0) r.Skip(32);                       // interaction object

        if (r.Get(1) != 0)                                   // aim-assist targeting
        {
            r.Skip(8);
            ulong flags = r.Get(4);
            if ((flags & 4) != 0 && r.Get(1) == 0) r.Skip(19 + 8);
            ulong target = r.Get(32);
            if (target != 0xFFFFFFFF && r.Get(1) != 0) r.Skip(5);
        }
        if (r.Get(1) != 0) r.Skip(4);                        // target object
        r.Skip(1 + 29);                                      // motion tracker, test flags
    }

    // ── Statborg (queue decoder header + game-state type 12) ──────────────────

    private static void ReadStatborg(byte[] payload, int itemType, int[][] latest, ref bool finalized)
    {
        var r = new BitReader(payload, 0, payload.Length);
        r.Skip(5);                                           // entity type (12)
        r.Skip(16 + 11);                                     // gamestate datum (salt, index)
        uint updateMask = (uint)r.Get(32);
        if (itemType == 2 && updateMask == 0) return;        // creation with no state

        uint mask = 0;
        var changed = new List<(int Slot, int[] Channels)>();
        for (int bit = 0; bit < 24; bit++)
        {
            if (r.Get(1) == 0) continue;
            mask |= 1u << bit;
            var channels = new int[11];
            for (int i = 0; i < 11; i++)
            {
                int raw = (int)r.Get(16);
                channels[i] = raw >= 32768 ? raw - 65536 : raw;
            }
            r.Skip(1);                                       // flag
            if (bit < 16) changed.Add((bit, channels));
        }
        bool finalFlag = false;
        if (r.Get(1) != 0) { mask |= 1u << 24; finalFlag = r.Get(1) != 0; }

        if (mask != updateMask) throw new InvalidDataException("Statborg update mask mismatch.");

        // combat-scoreboard.cjs: nothing after the finalizing update counts.
        if (finalized) return;
        foreach (var (slot, channels) in changed) latest[slot] = channels;
        if (finalFlag) finalized = true;
    }

    // ── Roster (film-initial-roster.cjs) ──────────────────────────────────────

    private sealed record RosterEntry(int Slot, string Xuid, string Gamertag);

    private static List<RosterEntry> ReadInitialRoster(byte[] b)
    {
        var list = new List<RosterEntry>();
        var seen = new HashSet<string>();
        for (int slot = 0; slot < 16; slot++)
        {
            int e = FlmhOffset + 0x310 + slot * 0xB8;
            if (b[e] == 0) continue;
            string xuid = Convert.ToHexString(b, e + 0x10, 8).ToLowerInvariant();
            if (xuid == "0000000000000000" || !seen.Add(xuid)) throw new InvalidDataException("Invalid initial roster identifier.");
            var sb = new StringBuilder();
            for (int i = 0; i < 16; i++)
            {
                char c = (char)(b[e + 0x18 + i * 2] | (b[e + 0x19 + i * 2] << 8));
                if (c == 0) break;
                sb.Append(c);
            }
            list.Add(new RosterEntry(slot, xuid, sb.ToString()));
        }
        return list;
    }

    // ── Helpers ───────────────────────────────────────────────────────────────

    private static string Ascii(byte[] b, int offset, int count) => Encoding.ASCII.GetString(b, offset, count);
    private static uint ReadU32LE(byte[] b, int p) => (uint)(b[p] | b[p + 1] << 8 | b[p + 2] << 16 | b[p + 3] << 24);
    private static uint ReadU32BE(byte[] b, int p) => (uint)(b[p] << 24 | b[p + 1] << 16 | b[p + 2] << 8 | b[p + 3]);
    private static int ReadU16BE(byte[] b, int p) => b[p] << 8 | b[p + 1];

    /// <summary>MSB-first bit reader over a byte range (the film's wire order).</summary>
    private sealed class BitReader
    {
        private readonly byte[] _b;
        private readonly long _start, _endBit;
        private long _pos;

        public BitReader(byte[] b, int byteOffset, int byteLength)
        {
            _b = b;
            _start = (long)byteOffset * 8;
            _pos = _start;
            _endBit = _start + (long)byteLength * 8;
        }

        public int Remaining => (int)(_endBit - _pos);

        public ulong Get(int n)
        {
            if (n < 0 || n > 64 || _pos + n > _endBit) throw new InvalidDataException("Bit read outside record.");
            ulong v = 0;
            for (int k = 0; k < n; k++)
            {
                long bit = _pos + k;
                v = (v << 1) | (uint)((_b[bit >> 3] >> (7 - (int)(bit & 7))) & 1);
            }
            _pos += n;
            return v;
        }

        public ulong Peek(int n) { long saved = _pos; ulong v = Get(n); _pos = saved; return v; }

        public void Skip(int n)
        {
            if (n < 0 || _pos + n > _endBit) throw new InvalidDataException("Bit skip outside record.");
            _pos += n;
        }

        public byte[] ReadBytes(int count)
        {
            var result = new byte[count];
            for (int i = 0; i < count; i++) result[i] = (byte)Get(8);
            return result;
        }
    }
}
