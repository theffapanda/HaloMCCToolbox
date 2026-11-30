using System.Buffers.Binary;
using System.Diagnostics;
using System.IO;

namespace HaloToolbox;

/// <summary>App-lifetime film archiving, independent of whether the Theater UI is loaded.</summary>
internal sealed class TheaterBackupMonitor : IDisposable
{
    internal static readonly string[] GameKeys = ["Halo2A", "Halo3", "Halo3ODST", "Halo4", "HaloReach"];
    internal static readonly string DefaultTemporaryRoot = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "AppData", "LocalLow", "MCC", "Temporary");
    internal static readonly string DefaultBackupRoot = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "HaloMCCToolbox", "TheaterBackups");

    private readonly string _temporaryRoot;
    private readonly string _backupRoot;
    private readonly TimeSpan _quietPeriod;
    private readonly TimeSpan _pollInterval;
    private readonly Dictionary<string, Candidate> _candidates = new(StringComparer.OrdinalIgnoreCase);
    private readonly CancellationTokenSource _stop = new();
    private Task? _worker;

    internal TheaterBackupMonitor(string temporaryRoot, string backupRoot,
        TimeSpan? quietPeriod = null, TimeSpan? pollInterval = null)
    {
        _temporaryRoot = temporaryRoot;
        _backupRoot = backupRoot;
        _quietPeriod = quietPeriod ?? TimeSpan.FromSeconds(5);
        _pollInterval = pollInterval ?? TimeSpan.FromSeconds(2);
    }

    internal void Start() => _worker ??= Task.Run(RunAsync);

    private async Task RunAsync()
    {
        try
        {
            while (!_stop.IsCancellationRequested)
            {
                ScanOnce(DateTimeOffset.UtcNow);
                await Task.Delay(_pollInterval, _stop.Token).ConfigureAwait(false);
            }
        }
        catch (OperationCanceledException) when (_stop.IsCancellationRequested) { }
    }

    // Polling also discovers folders created after startup and retries locked files without
    // relying on FileSystemWatcher event delivery. Only this worker accesses candidate state.
    internal void ScanOnce(DateTimeOffset now)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var game in GameKeys)
        {
            ScanFolder(game, Path.Combine(_temporaryRoot, game, "autosave"), true, now, seen);
            ScanFolder(game, Path.Combine(_temporaryRoot, "UserContent", game, "Movie"), false, now, seen);
        }
        foreach (var path in _candidates.Keys.Where(path => !seen.Contains(path)).ToArray())
            _candidates.Remove(path);
    }

    private void ScanFolder(string game, string folder, bool autosave, DateTimeOffset now, HashSet<string> seen)
    {
        try
        {
            if (!Directory.Exists(folder)) return;
            foreach (var path in Directory.EnumerateFiles(folder))
            {
                if (_stop.IsCancellationRequested) return;
                var extension = Path.GetExtension(path);
                // .temp is an in-progress recording, never a completed film candidate.
                if (!extension.Equals(".mov", StringComparison.OrdinalIgnoreCase) &&
                    !(autosave && extension.Equals(".film", StringComparison.OrdinalIgnoreCase))) continue;
                seen.Add(path);
                Observe(game, path, now);
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Trace.TraceWarning($"Theater scan will retry {folder}: {ex.Message}");
        }
    }

    private void Observe(string game, string path, DateTimeOffset now)
    {
        try
        {
            var info = new FileInfo(path);
            var stamp = new FileStamp(info.Length, info.LastWriteTimeUtc);
            if (!_candidates.TryGetValue(path, out var candidate) || candidate.Stamp != stamp)
            {
                _candidates[path] = new Candidate(stamp, now);
                return;
            }
            if (candidate.Completed || now - candidate.StableSince < _quietPeriod) return;

            // Keep the source handle for validation AND copying. FileShare.Read permits
            // readers but excludes existing/new writers and renames/deletes on Windows.
            using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            info.Refresh();
            if (source.Length != stamp.Length || info.LastWriteTimeUtc != stamp.ModifiedUtc) return;
            if (!HasCompletedFilmFooter(source)) return;

            string destination = Path.Combine(_backupRoot, game, CanonicalFileName(path));
            // MCC preserves its generated basename when promoting .film to .mov.
            // Use the same name for both, including after restarting the toolbox.
            if (!HasCompletedBackup(destination))
                PublishBackup(source, destination, stamp.ModifiedUtc);
            candidate.Completed = true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // A writer can hold a file open through a long pause. Start a fresh quiet
            // period after a sharing violation; do not give up after one attempt.
            if (_candidates.TryGetValue(path, out var candidate)) candidate.StableSince = now;
            Trace.TraceWarning($"Theater backup will retry {path}: {ex}");
        }
    }

    internal static string CanonicalFileName(string path) => Path.GetFileNameWithoutExtension(path) + ".mov";

    private static bool HasCompletedBackup(string path)
    {
        if (!File.Exists(path)) return false;
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return HasCompletedFilmFooter(stream);
    }

    private void PublishBackup(FileStream source, string destination, DateTime modifiedUtc)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(destination)!);
        string staging = destination + "." + Guid.NewGuid().ToString("N") + ".pending";
        try
        {
            source.Position = 0;
            using (var output = new FileStream(staging, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                var buffer = new byte[81920];
                int count;
                while ((count = source.Read(buffer, 0, buffer.Length)) > 0)
                {
                    _stop.Token.ThrowIfCancellationRequested();
                    output.Write(buffer, 0, count);
                }
                output.Flush(flushToDisk: true);
            }
            File.SetLastWriteTimeUtc(staging, modifiedUtc);
            _stop.Token.ThrowIfCancellationRequested();
            // Only a fully copied film becomes visible to the library. This also repairs
            // incomplete copies left by the previous fixed-delay backup implementation.
            File.Move(staging, destination, overwrite: true);
        }
        finally
        {
            try { File.Delete(staging); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            { Trace.TraceWarning($"Could not remove Theater staging file {staging}: {ex.Message}"); }
        }
    }

    internal static bool HasCompletedFilmFooter(Stream stream)
    {
        if (stream.Length < 29) return false;
        stream.Position = 0;
        Span<byte> magic = stackalloc byte[4];
        stream.ReadExactly(magic);
        if (!magic.SequenceEqual("_blf"u8)) return false;

        // Completed MCC films end in a BLF _eof chunk, optionally aligned with zero
        // padding. A quiet file alone is insufficient: recording can pause mid-match.
        var tail = new byte[(int)Math.Min(512, stream.Length)];
        stream.Position = stream.Length - tail.Length;
        stream.ReadExactly(tail);
        for (int i = tail.Length - 17; i >= 0; i--)
        {
            if (!tail.AsSpan(i, 4).SequenceEqual("_eof"u8)) continue;
            uint size = BinaryPrimitives.ReadUInt32BigEndian(tail.AsSpan(i + 4, 4));
            if (size < 17 || size > tail.Length - i) continue;
            int end = i + (int)size;
            if (tail.Length - end > 15) continue;
            bool paddingOnly = true;
            for (int j = end; j < tail.Length; j++) paddingOnly &= tail[j] == 0;
            if (paddingOnly) return true;
        }
        return false;
    }

    public void Dispose()
    {
        _stop.Cancel();
        _worker?.GetAwaiter().GetResult();
        _stop.Dispose();
    }

    private readonly record struct FileStamp(long Length, DateTime ModifiedUtc);
    private sealed class Candidate(FileStamp stamp, DateTimeOffset stableSince)
    {
        internal FileStamp Stamp { get; } = stamp;
        internal DateTimeOffset StableSince { get; set; } = stableSince;
        internal bool Completed { get; set; }
    }
}
