using System.Text;

namespace HaloToolbox.Checks;

/// <summary>
/// Builds a minimal, valid Halo 3 film (flmh v10.1 + flmd records) bit by bit, following the
/// layout Halo3FilmStatsReader reads. Only statborg updates are placed in the event queues;
/// a non-statborg queue item and a player action are included so skipping is exercised.
/// </summary>
internal static class SyntheticFilm
{
    public sealed record Slot(int Index, string Gamertag);

    /// <summary>One statborg update: per-slot channels (11 values) and whether it finalizes.</summary>
    public sealed record StatUpdate(Dictionary<int, int[]> Slots, bool Finalize = false);

    public static byte[] Build(IReadOnlyList<Slot> roster, IReadOnlyList<StatUpdate?> recordsUpdates)
    {
        // ── flmd records ──
        var flmd = new List<byte>();
        for (int i = 0; i < recordsUpdates.Count; i++)
        {
            byte[] record = Record((uint)i, recordsUpdates[i], withPlayerAction: i % 3 == 1);
            uint packed = (uint)record.Length; // type 0
            flmd.AddRange(BitConverter.GetBytes(packed));
            flmd.AddRange(record);
        }

        var file = new List<byte>();
        // _blf chunk (0x30 bytes) + filler chunk so flmh lands at 0x188.
        file.AddRange(Chunk("_blf", 0x30, littleEndianSize: false));
        file.AddRange(Chunk("chdr", 0x188 - 0x30, littleEndianSize: false));

        var flmh = new byte[0xFC80];
        Encoding.ASCII.GetBytes("flmh").CopyTo(flmh, 0);
        WriteU32BE(flmh, 4, 0xFC80);
        flmh[8] = 0; flmh[9] = 10;   // version 10
        flmh[10] = 0; flmh[11] = 1;  // .1
        foreach (var s in roster)
        {
            int e = 0x310 + s.Index * 0xB8;
            flmh[e] = 1;
            BitConverter.GetBytes(0x0009000000000000UL + (ulong)(s.Index + 1)).CopyTo(flmh, e + 0x10);
            var name = Encoding.Unicode.GetBytes(s.Gamertag);
            Array.Copy(name, 0, flmh, e + 0x18, Math.Min(name.Length, 32));
        }
        file.AddRange(flmh);

        var flmdHeader = new byte[12];
        Encoding.ASCII.GetBytes("flmd").CopyTo(flmdHeader, 0);
        BitConverter.GetBytes((uint)(12 + flmd.Count)).CopyTo(flmdHeader, 4); // flmd size is little-endian
        file.AddRange(flmdHeader);
        file.AddRange(flmd);
        file.AddRange(Chunk("_eof", 0x11, littleEndianSize: false));

        while (file.Count < 0xFE20) file.Add(0); // reader minimum size; trailing zeros are tolerated
        var bytes = file.ToArray();
        BitConverter.GetBytes((uint)recordsUpdates.Count).CopyTo(bytes, 0x220); // header tick count
        return bytes;
    }

    private static byte[] Chunk(string tag, int size, bool littleEndianSize)
    {
        var c = new byte[size];
        Encoding.ASCII.GetBytes(tag).CopyTo(c, 0);
        if (littleEndianSize) BitConverter.GetBytes((uint)size).CopyTo(c, 4);
        else WriteU32BE(c, 4, (uint)size);
        return c;
    }

    private static byte[] Record(uint update, StatUpdate? stats, bool withPlayerAction)
    {
        var w = new BitWriter();
        w.Put(0, 1);            // actor
        w.Put(0, 1);            // machines
        w.Put(0, 1);            // predictions
        w.Put(0, 1);            // camera
        for (int i = 0; i < 4; i++) w.Put(0, 1); // optional payloads
        w.Put(update, 32);
        w.Put(0, 4);            // flags
        if (withPlayerAction)
        {
            w.Put(1, 1); w.Put(1, 16);           // player 0 acts
            w.Put(0, 1);                          // context
            w.Put(0, 34 + 18 + 13 + 12 + 5 + 5);
            w.Put(1, 1); w.Put(0, 10);            // rotation present
            w.Put(0, 1 + 2 + 20 + 5 + 3 + 3 + 3 + 2);
            w.Put(4, 4); w.Put(0xDEADBEEF, 32);   // context type 4 + value
            w.Put(0, 6);                          // context extra (types 4/5/8)
            w.Put(0, 1);                          // interaction object
            w.Put(1, 1);                          // targeting present
            w.Put(0, 8); w.Put(4, 4);             // channels, flags (vector)
            w.Put(0, 1); w.Put(0, 19 + 8);        // non-zero vector
            w.Put(0x00010002, 32); w.Put(1, 1); w.Put(3, 5); // target datum + subtarget
            w.Put(1, 1); w.Put(0, 4);             // target object
            w.Put(0, 1 + 29);
        }
        else w.Put(0, 1);
        w.Put(0, 64);           // clock + random
        w.Put(0, 1);            // verification

        // Queue 0: one unrelated item, then statborg if any. Queue 1: empty.
        var items = new List<(int Type, byte[] Payload)> { (3, new byte[] { 0x7F, 0xFF, 0x00 }) }; // entity type 15 update, skipped
        if (stats is not null) items.Add((3, Statborg(stats)));
        w.Put((ulong)items.Count, 12);
        w.Put((ulong)items.Sum(x => x.Payload.Length + 32), 17);
        foreach (var (type, payload) in items)
        {
            w.Put((ulong)type, 4); w.Put((ulong)payload.Length, 10);
            foreach (var b in payload) w.Put(b, 8);
        }
        w.Put(0, 12); w.Put(0, 17);
        return w.ToBytes();
    }

    private static byte[] Statborg(StatUpdate u)
    {
        uint mask = 0;
        foreach (var slot in u.Slots.Keys) mask |= 1u << slot;
        if (u.Finalize) mask |= 1u << 24;

        var w = new BitWriter();
        w.Put(12, 5);                   // entity type statborg
        w.Put(0x1234, 16); w.Put(7, 11);// datum
        w.Put(mask, 32);
        for (int bit = 0; bit < 24; bit++)
        {
            if (!u.Slots.TryGetValue(bit, out var ch)) { w.Put(0, 1); continue; }
            w.Put(1, 1);
            for (int i = 0; i < 11; i++) w.Put((ulong)(ch[i] & 0xFFFF), 16);
            w.Put(0, 1);
        }
        if (u.Finalize) { w.Put(1, 1); w.Put(1, 1); } else w.Put(0, 1);
        return w.ToBytes();
    }

    /// <summary>Channels in film order: 0 round score, 1 game total, 2 kills, 3 deaths, 6 assists.</summary>
    public static int[] Channels(int score, int kills, int deaths, int assists)
        => new[] { score, score, kills, deaths, 0, 0, assists, 0, 0, 0, 0 };

    private static void WriteU32BE(byte[] b, int p, uint v)
    {
        b[p] = (byte)(v >> 24); b[p + 1] = (byte)(v >> 16); b[p + 2] = (byte)(v >> 8); b[p + 3] = (byte)v;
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
