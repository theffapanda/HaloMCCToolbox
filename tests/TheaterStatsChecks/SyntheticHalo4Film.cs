using System.Buffers.Binary;
using System.Text;

namespace HaloToolbox.Checks;

/// <summary>
/// Builds a minimal Halo 4 film (flmh 0x4c8f.1) whose update stream carries only incident
/// events, following the layout OtherFilmStatsReader reads. No player input is recorded.
/// </summary>
internal static class SyntheticHalo4Film
{
    public const uint Kill = 0x100, Death = 0x101, Assist = 0x102, GameOverWin = 0x103, Other = 0x104;

    public static readonly Dictionary<uint, string> MapNames = new()
    {
        [Kill] = "kill", [Death] = "death", [Assist] = "assist", [GameOverWin] = "game_over_win", [Other] = "headshot_kill",
    };

    /// <summary>One incident: name id, cause slot, effect slot, sequence number.</summary>
    public sealed record Incident(uint Id, int Cause, int Effect, int Sequence);

    public static byte[] Build((int Slot, string Gamertag, ulong Xuid)[] roster, ulong authorXuid, IReadOnlyList<Incident[]> updates)
    {
        var file = new List<byte>();
        file.AddRange(Chunk("_blf", 0x30));

        var chdr = Chunk("chdr", 0x100);
        BinaryPrimitives.WriteUInt64BigEndian(chdr.AsSpan(0x50), authorXuid);
        file.AddRange(chdr);

        const int headerBytes = 0x2d4e0;
        var flmh = new byte[headerBytes];
        Encoding.ASCII.GetBytes("flmh").CopyTo(flmh, 0);
        BinaryPrimitives.WriteUInt32BigEndian(flmh.AsSpan(4), headerBytes);
        BinaryPrimitives.WriteUInt16BigEndian(flmh.AsSpan(8), 0x4c8f);
        BinaryPrimitives.WriteUInt16BigEndian(flmh.AsSpan(10), 1);
        Encoding.ASCII.GetBytes(@"halo4\maps\synthetic").CopyTo(flmh, 0x1d204);
        BinaryPrimitives.WriteInt32LittleEndian(flmh.AsSpan(0x11c), updates.Count);
        foreach (var (slot, gamertag, xuid) in roster)
        {
            int p = 0x2c060 + slot * 0x148;
            flmh[p] = 1;
            BinaryPrimitives.WriteUInt64BigEndian(flmh.AsSpan(p + 0x16), xuid);
            Encoding.Unicode.GetBytes(gamertag).CopyTo(flmh, p + 0x20);
        }
        file.AddRange(flmh);

        var records = new List<byte>();
        for (int u = 0; u < updates.Count; u++)
        {
            byte[] record = Record(u, updates[u]);
            records.AddRange(BitConverter.GetBytes((uint)record.Length));
            records.AddRange(record);
        }
        var flmdHeader = new byte[16];
        Encoding.ASCII.GetBytes("flmd").CopyTo(flmdHeader, 0);
        BinaryPrimitives.WriteUInt32LittleEndian(flmdHeader.AsSpan(4), (uint)(12 + records.Count)); // extent = size + 4
        file.AddRange(flmdHeader);
        file.AddRange(records);
        file.AddRange(Chunk("_eof", 0x11));
        return file.ToArray();
    }

    private static byte[] Chunk(string tag, int size)
    {
        var c = new byte[size];
        Encoding.ASCII.GetBytes(tag).CopyTo(c, 0);
        BinaryPrimitives.WriteUInt32BigEndian(c.AsSpan(4), (uint)size);
        return c;
    }

    private static byte[] Record(int update, Incident[] incidents)
    {
        var w = new BitWriter();
        w.Put((ulong)update, 32);
        w.Put(0, 5);
        w.Put(0, 16);      // players mask
        w.Put(0, 1);       // actor
        w.Put(0, 1);       // machines
        w.Put(0, 1);       // actions
        w.Put(0, 17);      // mask of 4-bit fields
        w.Put(0, 1);       // extension
        w.Put(0, 4);
        for (int i = 0; i < 4; i++) w.Put(0, 1);
        w.Put(0, 12); w.Put(0, 17);                // queue A: empty
        var payloads = incidents.Select(Payload).ToList();
        w.Put((ulong)payloads.Count, 12);
        w.Put((ulong)payloads.Sum(p => p.Length + 16), 17);
        w.Put(0, 2);
        foreach (var p in payloads)
        {
            w.Put(1, 4); w.Put(0, 16); w.Put(0, 16); w.Put((ulong)p.Length, 13);
            foreach (var b in p) w.Put(b, 8);
        }
        return w.ToBytes();
    }

    private static byte[] Payload(Incident i)
    {
        var w = new BitWriter();
        w.Put(20, 7); w.Put(0, 2);                 // incident event, no references
        w.Put(i.Id, 32); w.Put(0, 8);
        if (i.Cause < 0) w.Put(1, 1); else { w.Put(0, 1); w.Put((ulong)i.Cause, 4); }
        if (i.Effect < 0) w.Put(1, 1); else { w.Put(0, 1); w.Put((ulong)i.Effect, 4); }
        w.Put(0, 16 + 16 + 7 + 3 + 11 + 2);
        w.Put(1, 1);                               // no 16-bit field
        w.Put(1, 1);                               // no 5-bit field
        w.Put(0, 1); w.Put((ulong)i.Sequence, 9);
        return w.ToBytes();
    }

    private sealed class BitWriter
    {
        private readonly List<bool> _bits = new();
        public void Put(ulong value, int n) { for (int k = n - 1; k >= 0; k--) _bits.Add(((value >> k) & 1) != 0); }
        public byte[] ToBytes()
        {
            var bytes = new byte[(_bits.Count + 7) / 8];
            for (int i = 0; i < _bits.Count; i++) if (_bits[i]) bytes[i >> 3] |= (byte)(0x80 >> (i & 7));
            return bytes;
        }
    }
}
