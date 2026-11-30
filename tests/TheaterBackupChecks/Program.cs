using System.Buffers.Binary;
using HaloToolbox;

System.Diagnostics.Trace.Listeners.Add(new System.Diagnostics.ConsoleTraceListener());
string root = Path.Combine(AppContext.BaseDirectory, "HaloTheaterChecks-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(root);
int assertions = 0;
try
{
    string temporary = Path.Combine(root, "Temporary");
    string backups = Path.Combine(root, "Backups");
    DateTimeOffset now = DateTimeOffset.UtcNow;
    using var monitor = new TheaterBackupMonitor(temporary, backups);
    void Scan(int seconds) => monitor.ScanOnce(now.AddSeconds(seconds));
    string Source(string game, string name, bool movie = false)
    {
        var folder = movie ? Path.Combine(temporary, "UserContent", game, "Movie")
            : Path.Combine(temporary, game, "autosave");
        Directory.CreateDirectory(folder);
        return Path.Combine(folder, name);
    }
    string Backup(string game, string name) => Path.Combine(backups, game, name);
    void Check(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
        assertions++;
    }

    // No directories at startup; the next scan must discover newly created folders.
    Scan(0);
    string film = Source("Halo3", "asq_test_12345678_12345678.film");
    byte[] complete = Film(128);
    File.WriteAllBytes(film, complete[..^32]); // header/data, but no final footer
    Scan(1);
    Scan(20);
    Check(!Directory.Exists(backups), "A quiet but unfinished film was backed up.");
    File.WriteAllBytes(film, complete);
    Scan(21);
    Scan(25);
    Check(!Directory.Exists(backups), "Final write did not restart the quiet period.");
    Scan(26);
    string archived = Backup("Halo3", "asq_test_12345678_12345678.mov");
    Check(File.ReadAllBytes(archived).SequenceEqual(complete), "Completed autosave was not archived intact.");
    Check(File.GetLastWriteTimeUtc(archived) == File.GetLastWriteTimeUtc(film), "Film date was not preserved.");

    // Theater promotion must not create or rewrite a second copy, even after restart.
    DateTime archiveTime = File.GetLastWriteTimeUtc(archived);
    string movie = Source("Halo3", "ASQ_TEST_12345678_12345678.mov", movie: true);
    File.Copy(film, movie);
    File.SetLastWriteTimeUtc(movie, archiveTime.AddMinutes(1));
    File.Delete(film);
    Scan(27);
    Scan(33);
    Check(Directory.GetFiles(Path.GetDirectoryName(archived)!, "*.mov").Length == 1,
        "Autosave-to-Movie promotion duplicated the backup.");
    Check(File.GetLastWriteTimeUtc(archived) == archiveTime, "Promotion rewrote the existing backup.");
    using (var restarted = new TheaterBackupMonitor(temporary, backups))
    {
        restarted.ScanOnce(now.AddSeconds(34));
        restarted.ScanOnce(now.AddSeconds(40));
    }
    Check(Directory.GetFiles(Path.GetDirectoryName(archived)!, "*.mov").Length == 1,
        "Restart duplicated the promoted film.");

    // A completed-looking file may still have a writer holding it through a long pause.
    string locked = Source("HaloReach", "asq_locked.film");
    using (var writer = new FileStream(locked, FileMode.Create, FileAccess.Write, FileShare.ReadWrite))
    {
        writer.Write(complete);
        writer.Flush(true);
        Scan(41);
        Scan(51);
        Check(!File.Exists(Backup("HaloReach", "asq_locked.mov")), "Backed up a file with an active writer.");
    }
    Scan(57);
    Scan(63); // last-write metadata can update when the writer closes
    Check(File.Exists(Backup("HaloReach", "asq_locked.mov")), "Locked file was not retried after close.");

    // Same-length edits must reset stability as well as growth.
    string edited = Source("Halo4", "asq_edited.film");
    File.WriteAllBytes(edited, complete);
    Scan(64);
    var editedBytes = complete.ToArray();
    editedBytes[55] ^= 0x7f;
    File.WriteAllBytes(edited, editedBytes);
    File.SetLastWriteTimeUtc(edited, now.UtcDateTime.AddMinutes(2));
    Scan(68);
    Scan(72);
    Check(!File.Exists(Backup("Halo4", "asq_edited.mov")), "Same-size edit did not reset stability.");
    Scan(73);
    Check(File.ReadAllBytes(Backup("Halo4", "asq_edited.mov")).SequenceEqual(editedBytes),
        "Backed up stale content after a same-size edit.");

    // Never archive .temp/.game/.map, including a .temp with a complete-looking footer.
    string recording = Source("Halo2A", "asq_recording.temp");
    File.WriteAllBytes(recording, complete);
    File.WriteAllBytes(Source("Halo2A", "asq_recording.game"), complete);
    File.WriteAllBytes(Source("Halo2A", "asq_recording.map"), complete);
    Scan(74);
    Scan(80);
    Check(!Directory.Exists(Path.Combine(backups, "Halo2A")), "Archived a non-final recording or non-film file.");
    File.Move(recording, Path.ChangeExtension(recording, ".film"));
    Scan(81);
    Scan(87);
    Check(File.Exists(Backup("Halo2A", "asq_recording.mov")), "Did not discover temp-to-film rename.");

    // Movie-only games go through the same write-completion gate.
    string directMovie = Source("Halo3ODST", "asq_movie.mov", movie: true);
    File.WriteAllBytes(directMovie, complete[..^20]);
    Scan(88);
    Scan(94);
    Check(!File.Exists(Backup("Halo3ODST", "asq_movie.mov")), "Archived a partially copied Movie file.");
    File.WriteAllBytes(directMovie, complete);
    Scan(95);
    Scan(101);
    Check(File.Exists(Backup("Halo3ODST", "asq_movie.mov")), "Completed Movie-only film was not archived.");

    // A failed backup must retry, and a prior truncated backup must be repaired.
    string retry = Source("HaloReach", "asq_retry.film");
    File.WriteAllBytes(retry, complete);
    string retryBackup = Backup("HaloReach", "asq_retry.mov");
    File.WriteAllBytes(retryBackup, [1, 2, 3]);
    using (var denied = new FileStream(retryBackup, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
    {
        Scan(102);
        Scan(108);
    }
    Scan(114);
    Check(File.ReadAllBytes(retryBackup).SequenceEqual(complete), "Failed backup was not retried/repaired.");
    Check(Directory.GetFiles(backups, "*.pending", SearchOption.AllDirectories).Length == 0,
        "A partial staging file was left after backup.");

    using (var badHeader = new MemoryStream(new byte[128]))
        Check(!TheaterBackupMonitor.HasCompletedFilmFooter(badHeader), "Accepted a non-film.");
    using (var garbage = new MemoryStream(complete.Concat(new byte[] { 1 }).ToArray()))
        Check(!TheaterBackupMonitor.HasCompletedFilmFooter(garbage), "Accepted data after the EOF padding.");
    var badSize = complete.ToArray();
    BinaryPrimitives.WriteUInt32BigEndian(badSize.AsSpan(complete.Length - 28, 4), 4096);
    using (var malformed = new MemoryStream(badSize))
        Check(!TheaterBackupMonitor.HasCompletedFilmFooter(malformed), "Accepted a truncated EOF chunk.");

    // Exercise the actual background loop without a Theater view or UI dispatcher.
    string liveRoot = Path.Combine(root, "Live");
    string liveBackups = Path.Combine(root, "LiveBackups");
    using (var live = new TheaterBackupMonitor(liveRoot, liveBackups,
        TimeSpan.FromMilliseconds(80), TimeSpan.FromMilliseconds(20)))
    {
        live.Start();
        var folder = Path.Combine(liveRoot, "Halo3", "autosave");
        Directory.CreateDirectory(folder);
        File.WriteAllBytes(Path.Combine(folder, "background.film"), complete);
        string result = Path.Combine(liveBackups, "Halo3", "background.mov");
        Check(SpinWait.SpinUntil(() => File.Exists(result), TimeSpan.FromSeconds(5)),
            "App-lifetime worker did not archive without a Theater page.");
        Check(File.ReadAllBytes(result).SequenceEqual(complete), "Background worker exposed a partial copy.");
    }

    Console.WriteLine($"PASS: {assertions} Theater backup checks.");
    // Optional read-only validation against actual MCC files. No game files are copied or modified.
    if (args.Length > 0)
    {
        int inspected = 0;
        foreach (var game in TheaterBackupMonitor.GameKeys)
        foreach (var folder in new[] { Path.Combine(args[0], game, "autosave"), Path.Combine(args[0], "UserContent", game, "Movie") })
        {
            if (!Directory.Exists(folder)) continue;
            foreach (var path in Directory.GetFiles(folder).Where(p => Path.GetExtension(p).ToLowerInvariant() is ".film" or ".mov"))
            {
                using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
                if (!TheaterBackupMonitor.HasCompletedFilmFooter(file)) throw new Exception($"Unrecognized/incomplete film: {path}");
                inspected++;
            }
        }
        Console.WriteLine($"PASS: completed-film markers recognized in {inspected} local MCC films (read-only).");
    }
}
finally
{
    Directory.Delete(root, recursive: true);
}

static byte[] Film(int length)
{
    var bytes = new byte[length];
    "_blf"u8.CopyTo(bytes);
    BinaryPrimitives.WriteUInt32BigEndian(bytes.AsSpan(4), 48);
    int eof = length - 32; // 17-byte EOF chunk followed by 15 bytes of alignment
    "_eof"u8.CopyTo(bytes.AsSpan(eof));
    BinaryPrimitives.WriteUInt32BigEndian(bytes.AsSpan(eof + 4), 17);
    bytes[eof + 9] = 1;
    bytes[eof + 11] = 1;
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(eof + 12), (uint)eof);
    return bytes;
}
