using System.IO;

namespace HaloToolbox;

/// <summary>The three rising tones that say a queue found a match, as a sound file made on the spot so it can be any loudness.</summary>
internal static class MatchSound
{
    private const int Rate = 44100, ToneMs = 220, FadeMs = 8;
    private static readonly int[] Pitches = [880, 1175, 1568];

    /// <param name="volume">0 (silent) to 100. Halfway sounds about half as loud, which is a quarter of the signal.</param>
    public static byte[] Wav(int volume)
    {
        double level = Math.Clamp(volume, 0, 100) / 100.0, peak = level * level * 0.9 * short.MaxValue;
        int perTone = Rate * ToneMs / 1000, fade = Rate * FadeMs / 1000, bytes = Pitches.Length * perTone * 2;
        using var stream = new MemoryStream(44 + bytes);
        using var file = new BinaryWriter(stream);
        file.Write("RIFF"u8); file.Write(36 + bytes); file.Write("WAVEfmt "u8);
        file.Write(16); file.Write((short)1); file.Write((short)1); // plain samples, one channel
        file.Write(Rate); file.Write(Rate * 2); file.Write((short)2); file.Write((short)16);
        file.Write("data"u8); file.Write(bytes);
        foreach (int pitch in Pitches)
            for (int i = 0; i < perTone; i++)
            {
                // Each tone fades in and out, or it would click.
                double edge = Math.Min(1, Math.Min(i, perTone - 1 - i) / (double)fade);
                file.Write((short)Math.Round(Math.Sin(2 * Math.PI * pitch * i / Rate) * peak * edge));
            }
        file.Flush();
        return stream.ToArray();
    }
}
