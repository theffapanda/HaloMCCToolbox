using System.Diagnostics;
using System.IO;
using System.Security.Cryptography;
using System.Text.Json;

namespace HaloToolbox;

/// <summary>An installed update that has not shown its window yet.</summary>
internal sealed record PendingUpdate(string Version, string Target, int Attempts);

internal sealed record UpdateState(PendingUpdate? Pending = null, string[]? Failed = null);

/// <summary>The update folder: the downloaded exe, and what is known about the last update.</summary>
internal sealed class UpdateStore(string folder)
{
    public string Folder => folder;
    private string StateFile => Path.Combine(folder, "update-state.json");

    public string StagedPath(Version version) => Path.Combine(folder, $"HaloMCCToolbox-{version}.exe");
    public static string BackupPath(string target) => target + ".previous";
    private static string FailedPath(string target) => target + ".failed";

    public UpdateState Read()
    {
        for (int attempt = 0; ; attempt++)
        {
            try { return File.Exists(StateFile) ? JsonSerializer.Deserialize<UpdateState>(File.ReadAllText(StateFile)) ?? new() : new(); }
            catch (IOException) when (attempt < 10) { Thread.Sleep(50); } // the other process is writing it
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException) { return new(); }
        }
    }

    public void Write(UpdateState state)
    {
        Directory.CreateDirectory(folder);
        string temporary = $"{StateFile}.{Environment.ProcessId}.tmp";
        File.WriteAllText(temporary, JsonSerializer.Serialize(state));
        for (int attempt = 0; ; attempt++)
        {
            try { File.Move(temporary, StateFile, overwrite: true); return; }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException && attempt < 10) { Thread.Sleep(50); }
        }
    }

    public bool HasFailed(Version version) => Read().Failed?.Contains(version.ToString()) == true;

    private void MarkFailed(string version)
    {
        var state = Read();
        Write(new UpdateState(null, [.. (state.Failed ?? []).Append(version).Distinct()]));
    }

    /// <summary>
    /// Called before the app does anything else. After two starts that never reached the window, the previous version
    /// is put back: returns true when this process must close because that version was started instead.
    /// </summary>
    public bool StartedBadly(string ownPath, Func<string, Process?> start)
    {
        TryDelete(FailedPath(ownPath));
        if (Read() is not { Pending: { } pending } state || !Same(pending.Target, ownPath)) return false;
        if (pending.Attempts < 2 || !File.Exists(BackupPath(ownPath)))
        {
            Write(state with { Pending = pending with { Attempts = pending.Attempts + 1 } });
            return false;
        }
        File.Move(ownPath, FailedPath(ownPath), overwrite: true); // Windows allows renaming a running exe
        File.Move(BackupPath(ownPath), ownPath);
        MarkFailed(pending.Version);
        start(ownPath)?.Dispose();
        return true;
    }

    /// <summary>The window is on screen, so the previous version is no longer needed.</summary>
    public void StartedWell(string ownPath)
    {
        var state = Read();
        if (state.Pending is not { } pending || !Same(pending.Target, ownPath)) return;
        Write(state with { Pending = null });
        TryDelete(BackupPath(ownPath));
    }

    /// <summary>Removes downloads that are no longer newer than this version.</summary>
    public void RemoveOld(Version current)
    {
        if (!Directory.Exists(folder)) return;
        foreach (string file in Directory.GetFiles(folder, "HaloMCCToolbox-*"))
            if (!Version.TryParse(Path.GetFileNameWithoutExtension(file)["HaloMCCToolbox-".Length..], out var version) || version <= current) TryDelete(file);
    }

    /// <summary>
    /// Replaces the exe at <paramref name="target"/> with <paramref name="staged"/>, once nothing runs it any more. With
    /// <paramref name="restart"/>, also starts the new version and puts the old one back if it closes before showing its window.
    /// </summary>
    public string Install(string staged, string target, string version, bool restart, Func<string, Process?> start, TimeSpan closeWait, TimeSpan startWait)
    {
        if (!WaitUntilClosed(target, closeWait)) return "The Toolbox was still running, so the update was left for later.";

        string arriving = target + ".new", backup = BackupPath(target);
        try
        {
            File.Copy(staged, arriving, overwrite: true);
            if (!Hash(arriving).SequenceEqual(Hash(staged))) throw new IOException("The copy does not match the download.");
            Write(Read() with { Pending = new PendingUpdate(version, target, 0) }); // first, so that a power cut during the swap is noticed
            File.Replace(arriving, target, backup, ignoreMetadataErrors: true);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            TryDelete(arriving);
            if (!File.Exists(target) && File.Exists(backup)) File.Move(backup, target);
            Write(Read() with { Pending = null });
            if (restart) start(target)?.Dispose();
            return $"The update could not be installed: {ex.Message}";
        }
        if (!restart) return $"Installed {version}.";

        string problem = "it closed before its window opened";
        try
        {
            using var app = start(target);
            for (var clock = Stopwatch.StartNew(); clock.Elapsed < startWait; Thread.Sleep(200))
            {
                // Read after the exit check, so a window that opened and was closed at once still counts.
                bool closed = app is null or { HasExited: true };
                if (Read().Pending is null) return $"Installed and started {version}.";
                if (closed) break;
            }
            if (app is { HasExited: false }) return $"Installed {version}; its window has not opened yet.";
        }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException) { problem = ex.Message; }

        if (!WaitUntilClosed(target, TimeSpan.FromSeconds(10))) return $"{version} did not start ({problem}), and is still in use.";
        File.Move(backup, target, overwrite: true);
        MarkFailed(version);
        start(target)?.Dispose();
        return $"{version} did not start ({problem}); the previous version is back.";
    }

    // Windows refuses to open a running exe for writing. This also waits for the proxy recovery helper, which is the same exe.
    private static bool WaitUntilClosed(string target, TimeSpan wait)
    {
        for (var clock = Stopwatch.StartNew(); ; Thread.Sleep(200))
        {
            try
            {
                using var file = new FileStream(target, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
                return true;
            }
            catch (FileNotFoundException) { return false; }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                if (clock.Elapsed > wait) return false;
            }
        }
    }

    internal static byte[] Hash(string path)
    {
        using var file = File.OpenRead(path);
        return SHA256.HashData(file);
    }

    internal static bool Same(string a, string b) => string.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase);

    internal static void TryDelete(string path)
    {
        try { File.Delete(path); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { } // still in use; removed at a later start
    }
}
