using System.Buffers.Binary;
using System.Text;

// Synthetic files contain no MCC assets. Values deliberately differ from the
// misleading title, and optional fields exercise variable-length trait blocks.
internal static class Fixtures
{
    internal static byte[] Megalo(string game, int primary, int secondary, int speed = 32947, int score = 37)
    {
        bool reach = game == "haloreach", h2a = game == "halo2a";
        var b = new Writer();
        b.Put(2, 4); b.Put(reach ? 107 : h2a ? 262 : 259, 32); b.Zero(32);
        b.Put(7, 4); b.Zero(32 + 256); b.Zero(reach ? 3 : 2); b.Zero(3); b.Put(2, 3); b.Zero(32 + 8);
        for (int i = 0; i < 2; i++) { b.Zero(128); b.Zero(8); b.Zero(1); }
        b.String("Misleading 50 kills", 16); b.Zero(16); b.Zero(8);
        b.Zero(reach ? 1 : 2); b.Put(1, 1); b.Zero(3); b.Put(12, 8); b.Put(1, 5); b.Zero(4);
        b.Zero(reach ? 12 : 3 + 8 + 4 + 16);
        b.Zero(reach ? 4 : 5); b.Zero(6 + 7); if (!reach) b.Zero(8);
        b.Put(5, 8); b.Zero(8 + 8 + 4 + 4 + 6);
        Traits(b, game); // Respawn.
        b.Zero(8 + (h2a ? 5 : 6));
        Traits(b, game, primary, secondary, speed);
        b.Zero(reach ? 16 : h2a ? 79 : 24);
        for (int i = 0; i < (reach ? 3 : 8); i++)
        {
            Traits(b, game);
            if (!reach) b.Zero(h2a ? 6 : 7);
        }
        if (reach) b.Zero(21 + 3);
        else b.Zero(64 + 7 + 32); // Empty requisitions.
        b.Zero(5);
        for (int i = 0; i < 8; i++) b.Zero(reach ? 4 + 1 + 4 + 1 + 96 + 5 : 6 + 1 + 4 + 1 + 128 + 5 + 37);
        b.Put(reach ? 3 : 6, reach ? 2 : 4);
        for (int i = 0; i < 30; i++)
        {
            b.Put(i == 0 ? 1 : 0, 1); b.Put(1, 1); // Visible first preset; absent name.
            b.Put(primary, 8); b.Put(secondary, 8); b.Zero(reach ? 8 + 4 : 24 + 5 + 6);
        }
        if (!reach)
        {
            b.Zero(5 + 8 + 48); b.String("initial_drop", 8); b.Zero(32);
            for (int i = 0; i < 3; i++) b.Zero(8);
            b.Zero(1);
            for (int i = 0; i < 32; i++) b.Zero(8 + 30);
            b.Zero(60);
        }
        b.Zero(5 + 5); // Empty script traits and options.
        b.Zero(reach ? 7 + 7 + 1 + 1 + 1 : 8 + 8 + 1 + 1 + 1 + 1);
        b.Zero(10 + 6 + 1 + 481); b.Put(score, 16);
        return Container(b.Bytes(), reach ? 54 : h2a ? 137 : 132);
    }

    private static void Traits(Writer b, string game, int primary = 253, int secondary = 253, int? speed = null)
    {
        bool reach = game == "haloreach", h2a = game == "halo2a";
        if (reach)
        {
            b.Put(4, 4); b.Put(2, 3); b.Zero(4); b.Put(1, 3); b.Zero(4 + 4 + 2 + 3 + 2 + 2);
            b.Put(6, 4); b.Put(10, 4); b.Put(primary, 8); b.Put(secondary, 8); b.Put(4, 4);
            b.Put(3, 2); b.Zero(2); b.Put(2, 2); b.Zero(2 + 2 + 2 + 8);
            b.Put(speed.HasValue ? 8 : 0, 5); b.Put(1, 4); b.Zero(4 + 2);
            b.Put(speed.HasValue ? 1 : 0, 1); if (speed.HasValue) b.Put(125, 9);
            b.Zero(3 + 2 + 2 + 3 + 4); b.Put(1, 3); b.Put(3, 3); b.Zero(2);
            return;
        }
        b.Zero(1); b.Put(1, 1); b.Put(32767, 16); // Explicit zero shields.
        b.Zero(11 + 10); // Other vitality overrides and toggles.
        b.Zero(22); // No weapon float overrides.
        b.Put(2, 2); b.Put(4, 5); b.Put(3, 2); b.Zero(24);
        b.Put(primary, 8); b.Put(secondary, 8); b.Zero(24);
        b.Put(speed.HasValue ? 1 : 0, 1); if (speed.HasValue) b.Put(speed.Value, 16);
        b.Zero(3 + (h2a ? 16 : 14));
        b.Zero(1 + 135 + (h2a ? 10 : 0));
        b.Zero(2 + (h2a ? 1 : 0)); b.Put(1, 3); b.Zero(14);
    }

    private static byte[] Container(byte[] payload, int major)
    {
        var result = new byte[48 + 704 + 40 + payload.Length + 12];
        void Chunk(int offset, string tag, int length, int version, int minor)
        {
            Encoding.ASCII.GetBytes(tag).CopyTo(result, offset);
            BinaryPrimitives.WriteInt32BigEndian(result.AsSpan(offset + 4), length);
            BinaryPrimitives.WriteUInt16BigEndian(result.AsSpan(offset + 8), (ushort)version);
            BinaryPrimitives.WriteUInt16BigEndian(result.AsSpan(offset + 10), (ushort)minor);
        }
        Chunk(0, "_blf", 48, 1, 2);
        Chunk(48, "chdr", 704, 10, 2);
        Encoding.Unicode.GetBytes("Misleading 50 kills\0").CopyTo(result, 192);
        Chunk(752, "mpvr", 40 + payload.Length, major, 1);
        BinaryPrimitives.WriteInt32BigEndian(result.AsSpan(788), payload.Length);
        payload.CopyTo(result, 792);
        Chunk(792 + payload.Length, "_eof", 12, 1, 1);
        return result;
    }

    private sealed class Writer
    {
        private readonly List<int> _bits = [];
        internal void Put(int value, int count)
        {
            for (int i = count - 1; i >= 0; i--) _bits.Add((value >> i) & 1);
        }
        internal void Zero(int count) { for (int i = 0; i < count; i++) _bits.Add(0); }
        internal void String(string value, int width) { foreach (char c in value) Put(c, width); Zero(width); }
        internal byte[] Bytes()
        {
            var result = new byte[(_bits.Count + 7) / 8];
            for (int i = 0; i < _bits.Count; i++) result[i / 8] |= (byte)(_bits[i] << (7 - i % 8));
            return result;
        }
    }
}
