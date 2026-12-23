using System.Diagnostics;
using System.IO;
using System.Net.Http;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace HaloToolbox;

/// <summary>A newer release whose signature is right.</summary>
internal sealed record AvailableUpdate(Version Version, string Sha256, long Size, string Url)
{
    /// <summary>What the release script signs. The version is part of it, so an old release cannot be passed off as new.</summary>
    public static byte[] SignedPart(string version, string sha256, long size) => Encoding.UTF8.GetBytes($"HaloMCCToolbox\n{version}\n{sha256.ToLowerInvariant()}\n{size}");

    /// <summary>Reads update.json. Null when it is incomplete or not signed with our key.</summary>
    public static AvailableUpdate? Read(string json, string url, string publicKey)
    {
        try
        {
            using var document = JsonDocument.Parse(json);
            var root = document.RootElement;
            string version = root.GetProperty("version").GetString()!, sha256 = root.GetProperty("sha256").GetString()!;
            long size = root.GetProperty("size").GetInt64();
            using var key = ECDsa.Create();
            key.ImportSubjectPublicKeyInfo(Convert.FromBase64String(publicKey), out _);
            if (!key.VerifyData(SignedPart(version, sha256, size), Convert.FromBase64String(root.GetProperty("signature").GetString()!), HashAlgorithmName.SHA256)) return null;
            return new AvailableUpdate(Version.Parse(version), sha256, size, url);
        }
        catch (Exception ex) when (ex is JsonException or KeyNotFoundException or InvalidOperationException or FormatException or ArgumentException or CryptographicException or OverflowException)
        {
            return null;
        }
    }
}

internal enum UpdateStep { Idle, Checking, UpToDate, WaitingForMcc, Downloading, Ready, Failed }

/// <summary>Looks on GitHub for a newer release, and downloads it while MCC is closed.</summary>
internal sealed class Updater(HttpClient http, UpdateStore store, Version current, string publicKey, Func<bool> mccRunning, Action<string> log)
{
    // By number, so renaming the repository does not break installed copies.
    private const string LatestRelease = "https://api.github.com/repositories/1178843026/releases/latest";
    private const string ExeName = "HaloMCCToolbox.exe", ManifestName = "update.json";
    // The private half stays on the developer's PC. tools\release.ps1 signs with it.
    public const string PublicKey = "MFkwEwYHKoZIzj0CAQYIKoZIzj0DAQcDQgAEja+LmnsxYANjn1dJKRT4WAsZuVVRxdq3WjbME8Z5D+Je/O3UCzfZ7PoQs56tG8oY1nDsUtgIHDnbhLWqn5j92g==";

    private readonly SemaphoreSlim _busy = new(1, 1);

    public UpdateStep Step { get; private set; }
    public AvailableUpdate? Update { get; private set; }
    public Version Current => current;
    /// <summary>Raised on any thread.</summary>
    public event Action? Changed;

    /// <summary>Only builds made by tools\release.ps1 update themselves, so a test build is never replaced.</summary>
    public static bool IsRelease { get; } = typeof(Updater).Assembly.GetCustomAttributes<AssemblyMetadataAttribute>()
        .Any(data => data is { Key: "UpdateChannel", Value: "github" });

    public static Version OwnVersion { get; } = typeof(Updater).Assembly.GetName().Version is { } version ? new Version(version.Major, version.Minor, version.Build) : new Version(0, 0, 0);

    public static string DefaultFolder => Environment.GetEnvironmentVariable("HALO_TOOLBOX_UPDATE_FOLDER") is { Length: > 0 } test ? test : Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "HaloMCCToolbox", "Update");

    public static bool IsMccRunning()
    {
        foreach (string name in new[] { "MCC-Win64-Shipping", "MCCWinStore-Win64-Shipping" })
        {
            var found = Process.GetProcessesByName(name);
            foreach (var process in found) process.Dispose();
            if (found.Length > 0) return true;
        }
        return false;
    }

    /// <summary>Asks GitHub for the latest release, then downloads it if it is newer.</summary>
    public async Task CheckAsync(CancellationToken stop = default)
    {
        if (Step == UpdateStep.Ready || !await _busy.WaitAsync(0, stop)) return;
        try
        {
            Set(UpdateStep.Checking);
            Update = await FindAsync(stop);
            if (Update is null) Set(UpdateStep.UpToDate);
            else await FetchAsync(Update, stop);
        }
        catch (Exception ex) when (IsExpected(ex, stop)) { Fail(ex); }
        finally { _busy.Release(); }
    }

    /// <summary>Continues a download that was waiting for MCC to close.</summary>
    public async Task ContinueAsync(CancellationToken stop = default)
    {
        if (Step != UpdateStep.WaitingForMcc || Update is not { } update || mccRunning() || !await _busy.WaitAsync(0, stop)) return;
        try { await FetchAsync(update, stop); }
        catch (Exception ex) when (IsExpected(ex, stop)) { Fail(ex); }
        finally { _busy.Release(); }
    }

    private static bool IsExpected(Exception ex, CancellationToken stop) =>
        ex is HttpRequestException or IOException or UnauthorizedAccessException or JsonException or InvalidOperationException or KeyNotFoundException ||
        ex is OperationCanceledException && !stop.IsCancellationRequested;

    private void Fail(Exception ex)
    {
        log($"Update check failed: {ex.Message}");
        Set(UpdateStep.Failed);
    }

    private async Task<AvailableUpdate?> FindAsync(CancellationToken stop)
    {
        string? exe = null, manifest = null;
        using (var document = JsonDocument.Parse(await ReadAsync(LatestRelease, stop)))
            foreach (var asset in document.RootElement.GetProperty("assets").EnumerateArray())
            {
                string name = asset.GetProperty("name").GetString()!, url = asset.GetProperty("browser_download_url").GetString()!;
                if (name == ExeName) exe = url; // exactly this name: beta files in the same release are not for everyone
                if (name == ManifestName) manifest = url;
            }
        if (exe is null || manifest is null) return null; // a release from before updates existed

        var update = AvailableUpdate.Read(await ReadAsync(manifest, stop), exe, publicKey);
        if (update is null)
        {
            log("The latest release is not signed correctly, so it was ignored.");
            return null;
        }
        if (update.Version <= current) return null;
        if (!store.HasFailed(update.Version)) return update;
        log($"Version {update.Version} did not start on this PC before, so it is skipped.");
        return null;
    }

    private async Task<string> ReadAsync(string url, CancellationToken stop)
    {
        using var limit = CancellationTokenSource.CreateLinkedTokenSource(stop);
        limit.CancelAfter(TimeSpan.FromSeconds(20));
        using var response = await http.GetAsync(url, limit.Token);
        response.EnsureSuccessStatusCode();
        return await response.Content.ReadAsStringAsync(limit.Token);
    }

    private async Task FetchAsync(AvailableUpdate update, CancellationToken stop)
    {
        string staged = store.StagedPath(update.Version), part = staged + ".part";
        if (Matches(staged, update)) // downloaded earlier
        {
            Set(UpdateStep.Ready);
            return;
        }
        if (mccRunning())
        {
            Set(UpdateStep.WaitingForMcc);
            return;
        }

        Set(UpdateStep.Downloading);
        Directory.CreateDirectory(store.Folder);
        bool gaveWay = false;
        try
        {
            using var response = await http.GetAsync(update.Url, HttpCompletionOption.ResponseHeadersRead, stop);
            response.EnsureSuccessStatusCode();
            await using var from = await response.Content.ReadAsStreamAsync(stop);
            await using var to = File.Create(part);
            var buffer = new byte[1 << 17];
            var looked = Stopwatch.StartNew();
            while (true)
            {
                using var stall = CancellationTokenSource.CreateLinkedTokenSource(stop);
                stall.CancelAfter(TimeSpan.FromSeconds(60));
                int count = await from.ReadAsync(buffer, stall.Token);
                if (count == 0) break;
                await to.WriteAsync(buffer.AsMemory(0, count), stop);
                if (to.Length > update.Size) throw new IOException("The download is larger than the release.");
                if (looked.Elapsed < TimeSpan.FromSeconds(1)) continue;
                looked.Restart();
                if (gaveWay = mccRunning()) break; // the game gets the connection
            }
        }
        catch
        {
            UpdateStore.TryDelete(part);
            throw;
        }
        if (gaveWay)
        {
            UpdateStore.TryDelete(part);
            Set(UpdateStep.WaitingForMcc);
            return;
        }
        if (!Matches(part, update))
        {
            UpdateStore.TryDelete(part);
            throw new IOException("The download does not match the release.");
        }
        File.Move(part, staged, overwrite: true);
        log($"Version {update.Version} is downloaded and ready.");
        Set(UpdateStep.Ready);
    }

    private static bool Matches(string path, AvailableUpdate update) =>
        File.Exists(path) && new FileInfo(path).Length == update.Size && string.Equals(Convert.ToHexString(UpdateStore.Hash(path)), update.Sha256, StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Starts the downloaded exe, which waits for this one to close and then replaces it. Throws when Windows refuses, or the
    /// person says no to the administrator question. Returns false when there is nothing to install, or the folder is
    /// protected and asking is not allowed.
    /// </summary>
    public bool StartInstaller(string target, bool restart, bool mayAsk)
    {
        if (Step != UpdateStep.Ready || Update is not { } update) return false;
        bool protectedFolder = !CanWrite(Path.GetDirectoryName(target)!);
        if (protectedFolder && !mayAsk) return false;

        string staged = store.StagedPath(update.Version);
        // Kept open while it starts, so the file that was checked is the file that runs.
        using var held = new FileStream(staged, FileMode.Open, FileAccess.Read, FileShare.Read);
        if (held.Length != update.Size || !string.Equals(Convert.ToHexString(SHA256.HashData(held)), update.Sha256, StringComparison.OrdinalIgnoreCase))
            throw new IOException("The downloaded update was changed, so it was not installed.");
        var start = new ProcessStartInfo(staged) { UseShellExecute = protectedFolder };
        if (protectedFolder) start.Verb = "runas";
        foreach (string argument in new[] { InstallArgument, target, update.Version.ToString(), restart ? "restart" : "stay-closed" }) start.ArgumentList.Add(argument);
        Process.Start(start)?.Dispose();
        return true;
    }

    private const string InstallArgument = "--install-update";

    /// <summary>The other side of <see cref="StartInstaller"/>: runs in the downloaded exe. Null when the arguments are for something else.</summary>
    public static Func<string>? InstallerFor(string[] arguments, string ownPath)
    {
        if (arguments is not [InstallArgument, var target, var version, var after] || !File.Exists(target)) return null;
        var store = new UpdateStore(Path.GetDirectoryName(ownPath)!);
        return () => store.Install(ownPath, target, version, after == "restart",
            path => Process.Start(new ProcessStartInfo(path) { UseShellExecute = false, WorkingDirectory = Path.GetDirectoryName(path) }),
            TimeSpan.FromMinutes(2), TimeSpan.FromSeconds(90));
    }

    private static bool CanWrite(string folder)
    {
        try
        {
            using var probe = new FileStream(Path.Combine(folder, $".toolbox-{Guid.NewGuid():N}"), FileMode.CreateNew, FileAccess.Write, FileShare.None, 1, FileOptions.DeleteOnClose);
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return false; }
    }

    private void Set(UpdateStep step)
    {
        Step = step;
        Changed?.Invoke();
    }
}
